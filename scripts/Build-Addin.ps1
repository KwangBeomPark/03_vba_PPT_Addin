# ============================================================================
# Build-Addin.ps1
# Builds PLToolsPPTAddin into release/ folder with safe underscore versioning
# ============================================================================

[CmdletBinding()]
param (
    [switch]$SkipRegistration,
    [switch]$PptmOnly
)

$ErrorActionPreference = "Stop"

# PowerPoint is single-instance: the COM automation below would attach to the
# user's session and quit it.
if (Get-Process -Name POWERPNT -ErrorAction SilentlyContinue) {
    throw "PowerPoint is running. Close it, then run the build again."
}

Write-Host "============================================================" -ForegroundColor Cyan
Write-Host " PL Tools PowerPoint Add-in Builder" -ForegroundColor Cyan
Write-Host "============================================================" -ForegroundColor Cyan

# 1. Paths Resolution & Version Detection
$projectRoot = Split-Path -Parent $PSScriptRoot
$releasePath = Join-Path $projectRoot "release"
$vbaDir = Join-Path $projectRoot "src\vba"
$ribbonXmlPath = Join-Path $projectRoot "src\ribbon\ribbonManu.xml"
$updateBasPath = Join-Path $vbaDir "Mod08_Update.bas"

if (-not (Test-Path $vbaDir)) {
    throw "VBA source directory not found at: $vbaDir"
}
if (-not (Test-Path $ribbonXmlPath)) {
    throw "Ribbon XML not found at: $ribbonXmlPath"
}

# Extract version from Mod08_Update.bas
$version = "1.0.2"
if (Test-Path $updateBasPath) {
    $vbaContent = Get-Content -LiteralPath $updateBasPath -Raw -Encoding utf8
    if ($vbaContent -match 'Public\s+Const\s+PL_TOOLS_VERSION\s+As\s+String\s*=\s*"([^"]+)"') {
        $version = $Matches[1]
    }
}
$safeVersionTag = "v" + ($version -replace '\.', '_') # e.g. v1_0_1 (safe from PowerPoint multi-dot parsing bugs)
Write-Host "Version: v$version (Archive tag: $safeVersionTag)" -ForegroundColor Green

# Remove legacy dist directory if exists
$legacyDist = Join-Path $projectRoot "dist"
if (Test-Path $legacyDist) {
    Remove-Item -Path $legacyDist -Recurse -Force -ErrorAction SilentlyContinue
}

if (-not (Test-Path $releasePath)) {
    New-Item -Path $releasePath -ItemType Directory | Out-Null
}

$versionedPptmName = "PLToolsPPTAddin_$safeVersionTag.pptm"
$versionedPpamName = "PLToolsPPTAddin_$safeVersionTag.ppam"

$finalPptmPath     = Join-Path $releasePath $versionedPptmName
$finalPpamPath     = Join-Path $releasePath $versionedPpamName

# Replace only the current version's outputs. Older release artifacts may contain
# a manually applied production signature and must not be removed by a rebuild.
if (-not $PptmOnly) {
    Remove-Item -LiteralPath $finalPpamPath -Force -ErrorAction SilentlyContinue
}
Remove-Item -LiteralPath $finalPptmPath -Force -ErrorAction SilentlyContinue

# 2. Configure AccessVBOM in Registry
Write-Host "`n[1/5] Enabling AccessVBOM in Registry for PowerPoint COM..." -ForegroundColor Yellow
$regKey = "HKCU:\Software\Microsoft\Office\16.0\PowerPoint\Security"
if (-not (Test-Path $regKey)) {
    New-Item -Path $regKey -Force | Out-Null
}
Set-ItemProperty -Path $regKey -Name "AccessVBOM" -Value 1 -Force

# 3. Create Base PPTM via PowerPoint COM
Write-Host "`n[2/5] Launching PowerPoint & importing VBA modules..." -ForegroundColor Yellow
$pptApp = $null
$pres = $null
try {
    $pptApp = New-Object -ComObject PowerPoint.Application
    
    # Standard modules (.bas) and class modules (.cls, e.g. Cls_AppEvents).
    $basFiles = @(Get-ChildItem -Path $vbaDir -File | Where-Object { $_.Extension -in '.bas', '.cls' } | Sort-Object Name)
    Write-Host "  Found $($basFiles.Count) VBA module(s) to import:"
    
    $pres = $pptApp.Presentations.Add(0) # msoFalse: headless without UI window
    foreach ($file in $basFiles) {
        Write-Host "    - Importing $($file.Name)..."
        $pres.VBProject.VBComponents.Import($file.FullName) | Out-Null
    }

    # ppSaveAsOpenXMLPresentationMacroEnabled = 25
    Write-Host "  Saving macro-enabled presentation ($versionedPptmName)..."
    $pres.SaveAs($finalPptmPath, 25)
    $pres.Close()
    $pres = $null
}
finally {
    if ($pres) {
        try { $pres.Close() } catch {}
        [System.Runtime.Interopservices.Marshal]::ReleaseComObject($pres) | Out-Null
    }
    if ($pptApp) {
        try { $pptApp.Quit() } catch {}
        [System.Runtime.Interopservices.Marshal]::ReleaseComObject($pptApp) | Out-Null
    }
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
}

# 4. Inject RibbonX XML into PPTM
Write-Host "`n[3/5] Injecting CustomUI (RibbonX XML)..." -ForegroundColor Yellow
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem

function Inject-RibbonX {
    param (
        [string]$ZipFilePath,
        [string]$RibbonXmlSource
    )
    
    $zip = [System.IO.Compression.ZipFile]::Open($ZipFilePath, [System.IO.Compression.ZipArchiveMode]::Update)
    try {
        # 1. Add or replace customUI/customUI14.xml
        $customUiEntry = $zip.GetEntry("customUI/customUI14.xml")
        if ($customUiEntry) { $customUiEntry.Delete() }
        $customUiEntry = $zip.CreateEntry("customUI/customUI14.xml")
        $ribbonContent = [System.IO.File]::ReadAllBytes($RibbonXmlSource)
        $entryStream = $customUiEntry.Open()
        $entryStream.Write($ribbonContent, 0, $ribbonContent.Length)
        $entryStream.Close()

        # 2. Update _rels/.rels
        $relsEntry = $zip.GetEntry("_rels/.rels")
        if ($relsEntry) {
            $streamReader = New-Object System.IO.StreamReader($relsEntry.Open(), [System.Text.Encoding]::UTF8)
            $relsXmlContent = $streamReader.ReadToEnd()
            $streamReader.Close()

            [xml]$relsXml = $relsXmlContent
            $nsManager = New-Object System.Xml.XmlNamespaceManager($relsXml.NameTable)
            $nsManager.AddNamespace("r", "http://schemas.openxmlformats.org/package/2006/relationships")

            $existingRel = $relsXml.SelectSingleNode("//r:Relationship[@Target='customUI/customUI14.xml']", $nsManager)
            if (-not $existingRel) {
                $newRel = $relsXml.CreateElement("Relationship", "http://schemas.openxmlformats.org/package/2006/relationships")
                $newRel.SetAttribute("Id", "rIdCustomUI")
                $newRel.SetAttribute("Type", "http://schemas.microsoft.com/office/2007/relationships/ui/extensibility")
                $newRel.SetAttribute("Target", "customUI/customUI14.xml")
                $relsXml.Relationships.AppendChild($newRel) | Out-Null

                $relsEntry.Delete()
                $newRelsEntry = $zip.CreateEntry("_rels/.rels")
                $newStream = $newRelsEntry.Open()
                $xmlWriter = [System.Xml.XmlWriter]::Create($newStream, (New-Object System.Xml.XmlWriterSettings -Property @{ Encoding = [System.Text.Encoding]::UTF8; Indent = $true }))
                $relsXml.Save($xmlWriter)
                $xmlWriter.Close()
                $newStream.Close()
            }
        }
    }
    finally {
        $zip.Dispose()
    }
}

Inject-RibbonX -ZipFilePath $finalPptmPath -RibbonXmlSource $ribbonXmlPath
Write-Host "  RibbonX successfully injected into PPTM."

if ($PptmOnly) {
    $pptmInfo = Get-Item $finalPptmPath
    Write-Host "`n============================================================" -ForegroundColor Cyan
    Write-Host " Signing Source Build Complete!" -ForegroundColor Cyan
    Write-Host "============================================================" -ForegroundColor Cyan
    Write-Host "  [OK] Signing source PPTM: $($pptmInfo.FullName) ($([Math]::Round($pptmInfo.Length / 1KB, 2)) KB)" -ForegroundColor Green
    Write-Host "  Next: apply the digital signature in PowerPoint, then save a PPAM manually."
    return
}

# 5. Build PPAM from PPTM by modifying ContentType
Write-Host "`n[4/5] Packaging Add-in ($versionedPpamName)..." -ForegroundColor Yellow
Copy-Item -Path $finalPptmPath -Destination $finalPpamPath -Force

$ppamZip = [System.IO.Compression.ZipFile]::Open($finalPpamPath, [System.IO.Compression.ZipArchiveMode]::Update)
try {
    $contentTypesEntry = $ppamZip.GetEntry("[Content_Types].xml")
    if ($contentTypesEntry) {
        $reader = New-Object System.IO.StreamReader($contentTypesEntry.Open(), [System.Text.Encoding]::UTF8)
        $ctXmlContent = $reader.ReadToEnd()
        $reader.Close()

        $ctXmlContent = $ctXmlContent.Replace(
            "application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml",
            "application/vnd.ms-powerpoint.addin.macroEnabled.main+xml"
        )

        $contentTypesEntry.Delete()
        $newCtEntry = $ppamZip.CreateEntry("[Content_Types].xml")
        $writer = New-Object System.IO.StreamWriter($newCtEntry.Open(), [System.Text.Encoding]::UTF8)
        $writer.Write($ctXmlContent)
        $writer.Flush()
        $writer.Close()
    }
}
finally {
    $ppamZip.Dispose()
}

# Copy registry setup script and .reg file to release folder
$setupBat = Join-Path $projectRoot "Setup-PLToolsSettings.bat"
$setupReg = Join-Path $projectRoot "PLTools_Settings.reg"
if (Test-Path $setupBat) {
    Copy-Item -Path $setupBat -Destination $releasePath -Force
}
if (Test-Path $setupReg) {
    Copy-Item -Path $setupReg -Destination $releasePath -Force
}

# 6. Verify and Deploy
Write-Host "`n[5/5] Deploying and Verifying artifacts..." -ForegroundColor Yellow
$ppamInfo = Get-Item $finalPpamPath
$pptmInfo = Get-Item $finalPptmPath
Write-Host "  [OK] Versioned PPAM:  $($ppamInfo.FullName) ($([Math]::Round($ppamInfo.Length / 1KB, 2)) KB)" -ForegroundColor Green
Write-Host "  [OK] Versioned PPTM:  $($pptmInfo.FullName) ($([Math]::Round($pptmInfo.Length / 1KB, 2)) KB)" -ForegroundColor Green
if (Test-Path (Join-Path $releasePath 'Setup-PLToolsSettings.bat')) {
    Write-Host "  [OK] Setup Script:    $(Join-Path $releasePath 'Setup-PLToolsSettings.bat')" -ForegroundColor Green
}
if (Test-Path (Join-Path $releasePath 'PLTools_Settings.reg')) {
    Write-Host "  [OK] Registry File:   $(Join-Path $releasePath 'PLTools_Settings.reg')" -ForegroundColor Green
}

if (-not $SkipRegistration) {
    $regScript = Join-Path $PSScriptRoot "Register-Addin.ps1"
    if (Test-Path $regScript) {
        # The build's PowerPoint instance can take a few seconds to exit, and
        # Register-Addin refuses to run while PowerPoint is still running.
        for ($wait = 0; $wait -lt 30 -and (Get-Process -Name POWERPNT -ErrorAction SilentlyContinue); $wait++) {
            Start-Sleep -Milliseconds 500
        }
        Write-Host "`nRegistering Add-in for AutoLoad in PowerPoint..." -ForegroundColor Yellow
        & $regScript
    }
}

Write-Host "`n============================================================" -ForegroundColor Cyan
Write-Host " Add-in Build & Deployment Complete! SUCCESS" -ForegroundColor Cyan
Write-Host "============================================================" -ForegroundColor Cyan
Write-Host "Release Artifacts (release/):"
Write-Host " 1. Production Add-in:    $finalPpamPath"
Write-Host " 2. Source Presentation:  $finalPptmPath"
if (Test-Path (Join-Path $releasePath 'Setup-PLToolsSettings.bat')) {
    Write-Host " 3. Setup Batch:          $(Join-Path $releasePath 'Setup-PLToolsSettings.bat')"
}
if (Test-Path (Join-Path $releasePath 'PLTools_Settings.reg')) {
    Write-Host " 4. Setup Registry:       $(Join-Path $releasePath 'PLTools_Settings.reg')"
}
Write-Host ""
