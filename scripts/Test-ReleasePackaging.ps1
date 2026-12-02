Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression
Add-Type -AssemblyName System.IO.Compression.FileSystem
$script:checks = 0
$productionScript = Join-Path $PSScriptRoot 'Package-SignedAddin.ps1'
$ownedRoot = Join-Path ([IO.Path]::GetTempPath()) ('pltools-release-fixture-' + [guid]::NewGuid().ToString('N'))
New-Item -ItemType Directory -Path $ownedRoot | Out-Null
$addinType = 'application/vnd.ms-powerpoint.addin.macroEnabled.main+xml'
$presentationType = 'application/vnd.ms-powerpoint.presentation.macroEnabled.main+xml'
function Assert-True([bool]$Value, [string]$Message) {
    if (-not $Value) { throw "Assertion failed: $Message" }
    $script:checks++
}
function Assert-Fails([scriptblock]$Action, [string]$Pattern) {
    $failure = $null
    try { & $Action | Out-Null } catch { $failure = $_.Exception.Message }
    Assert-True ($null -ne $failure -and $failure -like $Pattern) "Expected failure: $Pattern; received: $failure"
}
function New-Fixture([string]$Name) {
    $dir = Join-Path $ownedRoot $Name
    foreach ($sub in @('scripts', 'release', 'inputs')) { New-Item -ItemType Directory -Path (Join-Path $dir $sub) | Out-Null }
    Copy-Item -LiteralPath $productionScript -Destination (Join-Path $dir 'scripts\Package-SignedAddin.ps1')
    return $dir
}
function Invoke-Package([string]$Fixture, [hashtable]$Parameters) {
    & (Join-Path $Fixture 'scripts\Package-SignedAddin.ps1') @Parameters
}
function New-ZipFixture([string]$Path, [string]$MainType, [string]$SignaturePart) {
    $zip = [IO.Compression.ZipFile]::Open($Path, [IO.Compression.ZipArchiveMode]::Create)
    try {
        $parts = @{
            '[Content_Types].xml' = '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Override PartName="/ppt/presentation.xml" ContentType="' + $MainType + '"/></Types>'
            'ppt/vbaProject.bin' = 'NEUTRAL FIXTURE: not a real VBA project'
        }
        if ($SignaturePart) { $parts[$SignaturePart] = 'NEUTRAL FIXTURE: not a cryptographic signature' }
        foreach ($name in $parts.Keys) {
            $writer = New-Object IO.StreamWriter($zip.CreateEntry($name).Open())
            try { $writer.Write($parts[$name]) } finally { $writer.Dispose() }
        }
    } finally { $zip.Dispose() }
}
function Hash([string]$Path) { return (Get-FileHash -LiteralPath $Path -Algorithm SHA256).Hash.ToLowerInvariant() }
try {
    $mode = New-Fixture 'modes'
    Assert-Fails { Invoke-Package $mode @{} } '*exactly one*'
    Assert-Fails { Invoke-Package $mode @{StageOnly=$true; PackageOnly=$true} } '*exactly one*'
    Assert-Fails { Invoke-Package $mode @{StageOnly=$true; AllowOverwrite=$true} } '*not supported*'
    Assert-Fails { Invoke-Package $mode @{PackageOnly=$true; DeployToUserAddIns=$true} } '*not supported*'
    Assert-Fails { Invoke-Package $mode @{PackageOnly=$true} } '*requires*'
    Assert-Fails { Invoke-Package $mode @{PackageOnly=$true; SourcePptmPath='unused.pptm'} } '*forbidden*'

    $stage = New-Fixture 'stage'
    $source = Join-Path $stage 'inputs\source.pptm'
    New-ZipFixture $source $presentationType ''
    $protected = Join-Path $stage 'release\PLToolsPPTAddin_v1_4_0.ppam'
    [IO.File]::WriteAllText($protected, 'preserved existing release')
    $protectedHash = Hash $protected
    $sourceHash = Hash $source
    Invoke-Package $stage @{StageOnly=$true; SourcePptmPath=$source}
    Assert-True ((Hash $source) -ceq $sourceHash) 'Staging preserves source bytes'
    Assert-True ((Hash $protected) -ceq $protectedHash) 'Staging preserves existing PPAM bytes'
    Assert-True (@(Get-ChildItem -LiteralPath (Join-Path $stage 'release') -File).Count -eq 1) 'Staging creates no official release files'
    $stageFiles = @(Get-ChildItem -LiteralPath (Join-Path $stage 'build') -Filter '*.ppam' -Recurse)
    Assert-True ($stageFiles.Count -eq 1) 'Staging writes a unique build directory'

    foreach ($invalid in @('unsigned', 'false-signature', 'wrong-type')) {
        $fixture = New-Fixture $invalid
        $candidatePath = Join-Path $fixture 'inputs\candidate.ppam'
        $type = $addinType
        $signature = ''
        if ($invalid -eq 'false-signature') { $signature = 'ppt/media/SignLogo.bin' }
        if ($invalid -eq 'wrong-type') { $type = $presentationType; $signature = 'ppt/vbaProjectSignature.bin' }
        New-ZipFixture $candidatePath $type $signature
        $pattern = '*signature part*'
        if ($invalid -eq 'wrong-type') { $pattern = '*not a macro-enabled*' }
        Assert-Fails { Invoke-Package $fixture @{PackageOnly=$true; SignedPpamPath=$candidatePath; OfficeVerifiedSha256=(Hash $candidatePath)} } $pattern
        Assert-True (@(Get-ChildItem -LiteralPath (Join-Path $fixture 'release') -File).Count -eq 0) "$invalid leaves official release untouched"
    }

    $valid = New-Fixture 'attested-container'
    $candidatePath = Join-Path $valid 'inputs\candidate.ppam'
    New-ZipFixture $candidatePath $addinType 'ppt/vbaProjectSignature.bin'
    $inputHash = Hash $candidatePath
    Assert-Fails { Invoke-Package $valid @{PackageOnly=$true; SignedPpamPath=$candidatePath; OfficeVerifiedSha256=('0' * 64)} } '*does not match*'
    Invoke-Package $valid @{PackageOnly=$true; SignedPpamPath=$candidatePath; OfficeVerifiedSha256=$inputHash}
    $release = Join-Path $valid 'release'
    Assert-True (@(Get-ChildItem -LiteralPath $release -File).Count -eq 3) 'Package emits exactly three selected assets'
    Assert-True ((Hash (Join-Path $release 'PLToolsPPTAddin-v1.4.0.ppam')) -ceq $inputHash) 'Package copies exact attested PPAM bytes'
    Assert-True ((Hash $candidatePath) -ceq $inputHash) 'Package preserves final input bytes'
    $manifest = Get-Content -Raw -LiteralPath (Join-Path $release 'build-manifest.v1.4.0.json') | ConvertFrom-Json
    Assert-True ($manifest.office_verification.user_attested -eq $true -and $manifest.office_verification.cryptographically_verified_by_script -eq $false) 'Fixture is explicitly not cryptographically verified'
    Assert-True ($manifest.source.reviewed_clean_commit_verified -eq $false -and $manifest.source.version_matches_source_verified -eq $false -and @($manifest.remaining_publication_gates).Count -gt 0) 'Unresolved source provenance remains an explicit publication gate'
    $rows = @(Get-Content -LiteralPath (Join-Path $release 'SHA256SUMS.v1.4.0.txt'))
    Assert-True ($rows.Count -eq 2) 'Checksums cover PPAM and manifest'
    foreach ($row in $rows) {
        $fields = $row -split '  ', 2
        Assert-True ((Hash (Join-Path $release $fields[1])) -ceq $fields[0]) 'Checksum agrees with selected asset bytes'
    }
    $hashes = @{}
    Get-ChildItem -LiteralPath $release -File | ForEach-Object { $hashes[$_.Name] = Hash $_.FullName }
    Invoke-Package $valid @{PackageOnly=$true; SignedPpamPath=$candidatePath; OfficeVerifiedSha256=$inputHash}
    Get-ChildItem -LiteralPath $release -File | ForEach-Object { Assert-True ((Hash $_.FullName) -ceq $hashes[$_.Name]) 'Repeated packaging preserves official bytes' }

    foreach ($collisionName in @('build-manifest.v1.4.0.json', 'SHA256SUMS.v1.4.0.txt', 'PLToolsPPTAddin-v1.4.0.ppam')) {
        $fixture = New-Fixture ('collision-' + $collisionName)
        $candidate = Join-Path $fixture 'inputs\candidate.ppam'
        Copy-Item -LiteralPath $candidatePath -Destination $candidate
        $collision = Join-Path (Join-Path $fixture 'release') $collisionName
        [IO.File]::WriteAllText($collision, 'existing different official bytes')
        $oldHash = Hash $collision
        Assert-Fails { Invoke-Package $fixture @{PackageOnly=$true; SignedPpamPath=$candidate; OfficeVerifiedSha256=$inputHash} } '*Existing official file differs*'
        Assert-True ((Hash $collision) -ceq $oldHash) 'Conflicting existing asset bytes are preserved'
        Assert-True (@(Get-ChildItem -LiteralPath (Join-Path $fixture 'release') -File).Count -eq 1) 'All collisions are checked before any promotion'
    }
    # Inject a file-system failure before the second promotion in an isolated
    # copy, exercising the production rollback without modifying real assets.
    $rollback = New-Fixture 'promotion-failure'
    $rollbackInput = Join-Path $rollback 'inputs\candidate.ppam'
    Copy-Item -LiteralPath $candidatePath -Destination $rollbackInput
    $rollbackScript = Join-Path $rollback 'scripts\Package-SignedAddin.ps1'
    $scriptText = [IO.File]::ReadAllText($rollbackScript)
    $moveLine = '[IO.File]::Move((Join-Path $packageDir $name), (Join-Path $releaseDir $name))'
    Assert-True ($scriptText.Contains($moveLine)) 'Failure injection targets the actual promotion operation'
    $scriptText = $scriptText.Replace($moveLine, 'if ($promoted.Count -eq 1) { throw ''Injected promotion failure'' }; ' + $moveLine)
    [IO.File]::WriteAllText($rollbackScript, $scriptText)
    Assert-Fails { Invoke-Package $rollback @{PackageOnly=$true; SignedPpamPath=$rollbackInput; OfficeVerifiedSha256=$inputHash} } '*Injected promotion failure*'
    Assert-True (@(Get-ChildItem -LiteralPath (Join-Path $rollback 'release') -File).Count -eq 0) 'Failed promotion rolls back every newly promoted file'
    Assert-True (@(Get-ChildItem -LiteralPath (Join-Path $rollback 'build') -File -Recurse).Count -eq 3) 'Failed candidate remains in owned build staging for inspection'
    $changed = New-Fixture 'external-change-during-failure'
    $changedInput = Join-Path $changed 'inputs\candidate.ppam'
    Copy-Item -LiteralPath $candidatePath -Destination $changedInput
    $changedScript = Join-Path $changed 'scripts\Package-SignedAddin.ps1'
    $scriptText = [IO.File]::ReadAllText($changedScript)
    $injection = 'if ($promoted.Count -eq 1) { [IO.File]::WriteAllText((Join-Path $releaseDir $assetName), ''externally changed bytes''); throw ''Injected promotion failure'' }; '
    [IO.File]::WriteAllText($changedScript, $scriptText.Replace($moveLine, $injection + $moveLine))
    Assert-Fails { Invoke-Package $changed @{PackageOnly=$true; SignedPpamPath=$changedInput; OfficeVerifiedSha256=$inputHash} } '*externally changed*manual inspection*'
    Assert-True ([IO.File]::ReadAllText((Join-Path $changed 'release\PLToolsPPTAddin-v1.4.0.ppam')) -ceq 'externally changed bytes') 'Rollback preserves bytes changed externally after promotion'
    Write-Host "PASS: $script:checks release-packaging assertions. All archives are neutral fixtures; no Office signing, installation, or publication was performed."
} finally {
    $resolved = [IO.Path]::GetFullPath($ownedRoot)
    $tempRoot = [IO.Path]::GetFullPath([IO.Path]::GetTempPath())
    if (-not $resolved.StartsWith($tempRoot, [StringComparison]::OrdinalIgnoreCase) -or (Split-Path -Leaf $resolved) -notlike 'pltools-release-fixture-*') { throw 'Refusing cleanup outside owned temporary fixture.' }
    Remove-Item -LiteralPath $resolved -Recurse -Force
}
