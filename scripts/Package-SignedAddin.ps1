param (
    [ValidatePattern('^v?\d+[_.]\d+[_.]\d+$')][string]$Version = 'v1_4_0',
    [switch]$StageOnly, [switch]$PackageOnly,
    [string]$SourcePptmPath, [string]$SignedPpamPath,
    [ValidatePattern('^[a-fA-F0-9]{64}$')][string]$OfficeVerifiedSha256,
    [switch]$DeployToUserAddIns, [switch]$AllowOverwrite
)
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
if ($StageOnly.IsPresent -eq $PackageOnly.IsPresent) { throw 'Select exactly one explicit mode: -StageOnly or -PackageOnly.' }
if ($AllowOverwrite -or $DeployToUserAddIns) { throw 'Overwriting official files and installing add-ins are not supported by this release preparation script.' }
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
$repoRoot = Split-Path -Parent $PSScriptRoot
$releaseDir = Join-Path $repoRoot 'release'
$dottedVersion = $Version -replace '^v', '' -replace '_', '.'
$legacyVersion = 'v' + $dottedVersion.Replace('.', '_')
$signatureNames = @('ppt/vbaProjectSignature.bin', 'ppt/vbaProjectSignatureAgile.bin', 'ppt/vbaProjectSignatureV3.bin')
$addinType = 'application/vnd.ms-powerpoint.addin.macroEnabled.main+xml'
$presentationType = 'application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml'
$utf8 = New-Object Text.UTF8Encoding($false)
function Read-PowerPointMainType($zip) {
    $entry = $zip.GetEntry('[Content_Types].xml')
    if (-not $entry) { throw 'PowerPoint content types are missing.' }
    $reader = New-Object IO.StreamReader($entry.Open())
    try { [xml]$types = $reader.ReadToEnd() } finally { $reader.Dispose() }
    $main = @($types.DocumentElement.ChildNodes | Where-Object { $_.LocalName -eq 'Override' -and $_.GetAttribute('PartName') -eq '/ppt/presentation.xml' })
    if ($main.Count -ne 1) { throw 'Required presentation content type is missing or duplicated.' }
    return [pscustomobject]@{ Types = $types; Main = $main[0]; Entry = $entry }
}
if ($StageOnly) {
    if ($SignedPpamPath -or $OfficeVerifiedSha256) { throw 'Signed input and Office attestation belong to -PackageOnly.' }
    if (-not $SourcePptmPath) { $SourcePptmPath = Join-Path $releaseDir "PLToolsPPTAddin_$legacyVersion.pptm" }
    $source = Get-Item -LiteralPath $SourcePptmPath
    if ($source.PSIsContainer -or $source.Extension -ine '.pptm') { throw 'Staging requires a PPTM file.' }
    $stageDir = Join-Path $repoRoot ('build\addin-stage-' + [guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $stageDir | Out-Null
    $stagePath = Join-Path $stageDir "PLToolsPPTAddin_$legacyVersion.ppam"
    Copy-Item -LiteralPath $source.FullName -Destination $stagePath
    $zip = [IO.Compression.ZipFile]::Open($stagePath, [IO.Compression.ZipArchiveMode]::Update)
    try {
        $content = Read-PowerPointMainType $zip
        if ($content.Main.GetAttribute('ContentType') -cne $presentationType) { throw 'Source is not a macro-enabled PowerPoint presentation.' }
        $content.Main.SetAttribute('ContentType', $addinType)
        $content.Entry.Delete()
        $newEntry = $zip.CreateEntry('[Content_Types].xml')
        $writer = New-Object IO.StreamWriter($newEntry.Open(), $utf8)
        try { $writer.Write($content.Types.OuterXml) } finally { $writer.Dispose() }
    } finally { $zip.Dispose() }
    Write-Host "Unverified staging PPAM: $stagePath"
    Write-Host 'PowerPoint cannot save a PPAM: sign the source PPTM, then stage from it. Confirm the staged vbaProject.bin and signature parts match the signed PPTM before packaging. Existing release files were preserved.'
    return
}
if ($SourcePptmPath) { throw 'PPTM conversion is forbidden in -PackageOnly.' }
if (-not $SignedPpamPath -or -not $OfficeVerifiedSha256) { throw '-PackageOnly requires -SignedPpamPath and -OfficeVerifiedSha256 attesting Office verification of those exact saved bytes.' }
$inputFile = Get-Item -LiteralPath $SignedPpamPath
if ($inputFile.PSIsContainer -or $inputFile.Extension -ine '.ppam') { throw 'Packaging requires an existing final PPAM file.' }
$inputHash = (Get-FileHash -LiteralPath $inputFile.FullName -Algorithm SHA256).Hash.ToLowerInvariant()
if ($inputHash -cne $OfficeVerifiedSha256.ToLowerInvariant()) { throw 'Office verification attestation does not match the final PPAM bytes.' }
# Read-only inspection: signature parts do not prove certificate or signature validity.
$zip = [IO.Compression.ZipFile]::OpenRead($inputFile.FullName)
try {
    $content = Read-PowerPointMainType $zip
    if ($content.Main.GetAttribute('ContentType') -cne $addinType -or -not $zip.GetEntry('ppt/vbaProject.bin')) { throw 'Final input is not a macro-enabled PowerPoint add-in.' }
    $components = @($signatureNames | Where-Object { $part = $zip.GetEntry($_); $null -ne $part -and $part.Length -gt 0 })
    if (-not $components.Count) { throw 'Final PPAM has no recognized nonempty VBA signature part.' }
} finally { $zip.Dispose() }
$assetName = "PLToolsPPTAddin-v$dottedVersion.ppam"
$manifestName = "build-manifest.v$dottedVersion.json"
$checksumsName = "SHA256SUMS.v$dottedVersion.txt"
$packageDir = Join-Path $repoRoot ('build\addin-package-' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $packageDir | Out-Null
$stagedAsset = Join-Path $packageDir $assetName
Copy-Item -LiteralPath $inputFile.FullName -Destination $stagedAsset
$assetHash = (Get-FileHash -LiteralPath $stagedAsset -Algorithm SHA256).Hash.ToLowerInvariant()
if ($assetHash -cne $inputHash) { throw 'PPAM changed while preparing the release. Reverify the final file in Office.' }
$manifest = [ordered]@{
    product_id = 'App03_vba_PPT_Addin'; name = 'PLToolsPPTAddin'; version = $dottedVersion; package_type = 'Office-Addin-PPAM'
    vba_signature_component_present = $true; signature_components = $components
    vba_signature_notice = 'Known signature parts are present; this script does not cryptographically validate VBA signatures. Office verification is a user attestation bound to the final SHA-256.'
    office_verification = [ordered]@{ user_attested = $true; sha256 = $assetHash; cryptographically_verified_by_script = $false }
    source = [ordered]@{ commit = $null; reviewed_clean_commit_verified = $false; version_matches_source_verified = $false }
    remaining_publication_gates = @('Establish the matching reviewed clean source commit and verify source version; this packager cannot infer provenance from a PPAM container.')
    artifacts = @([ordered]@{ name = $assetName; bytes = (Get-Item -LiteralPath $stagedAsset).Length; sha256 = $assetHash })
}
$stagedManifest = Join-Path $packageDir $manifestName
[IO.File]::WriteAllText($stagedManifest, ($manifest | ConvertTo-Json -Depth 8) + [Environment]::NewLine, $utf8)
$manifestHash = (Get-FileHash -LiteralPath $stagedManifest -Algorithm SHA256).Hash.ToLowerInvariant()
$checksumText = "$assetHash  $assetName" + [Environment]::NewLine + "$manifestHash  $manifestName" + [Environment]::NewLine
[IO.File]::WriteAllText((Join-Path $packageDir $checksumsName), $checksumText, $utf8)
# Inspect every destination before any promotion. Existing official files are immutable.
$names = @($assetName, $manifestName, $checksumsName)
$missing = @()
$expectedHashes = @{}
foreach ($name in $names) {
    $target = Join-Path $releaseDir $name
    $expectedHashes[$name] = (Get-FileHash -LiteralPath (Join-Path $packageDir $name) -Algorithm SHA256).Hash
    if (Test-Path -LiteralPath $target) {
        $oldHash = (Get-FileHash -LiteralPath $target -Algorithm SHA256).Hash
        $newHash = $expectedHashes[$name]
        if ($oldHash -cne $newHash) { throw "Existing official file differs: $target. Preserve it and prepare a new version. Candidate retained at $packageDir." }
    } else { $missing += $name }
}
if (-not (Test-Path -LiteralPath $releaseDir)) { New-Item -ItemType Directory -Path $releaseDir | Out-Null }
$promoted = New-Object 'System.Collections.Generic.List[string]'
try {
    foreach ($name in $missing) {
        # File.Move refuses an existing destination, including a concurrent write.
        [IO.File]::Move((Join-Path $packageDir $name), (Join-Path $releaseDir $name))
        $promoted.Add($name)
    }
} catch {
    $promotionFailure = $_
    $rollbackProblems = @()
    foreach ($name in $promoted) {
        $target = Join-Path $releaseDir $name
        try {
            if (-not (Test-Path -LiteralPath $target) -or (Get-FileHash -LiteralPath $target -Algorithm SHA256).Hash -cne $expectedHashes[$name]) {
                $rollbackProblems += $target
                continue
            }
            [IO.File]::Move($target, (Join-Path $packageDir $name))
        } catch { $rollbackProblems += $target }
    }
    if ($rollbackProblems.Count) { throw "Promotion failed; externally changed or unavailable files were preserved for manual inspection: $($rollbackProblems -join ', '). Candidate: $packageDir. Original error: $($promotionFailure.Exception.Message)" }
    throw $promotionFailure
}
Write-Host "Prepared three release files for v$dottedVersion. Office verification is user-attested. Reviewed source-commit/version provenance remains a publication gate. Publication and installation were not performed."
