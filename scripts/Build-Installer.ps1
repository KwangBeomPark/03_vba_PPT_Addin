param (
    # signtool.exe from the Windows SDK: -SignToolPath, else $env:PLTOOLS_SIGNTOOL, else signtool on PATH.
    [string]$SignToolPath = $(if ($env:PLTOOLS_SIGNTOOL) { $env:PLTOOLS_SIGNTOOL } else { (Get-Command signtool.exe -ErrorAction SilentlyContinue).Source }),
    [ValidatePattern('^[A-Fa-f0-9]{40}$')][string]$CertThumbprint = 'E9C72CF5090840A1805296525D56BE680622A7FD',
    [string]$TimestampUrl = 'http://timestamp.digicert.com',
    [string]$IsccPath = (Join-Path $env:LOCALAPPDATA 'Programs\Inno Setup 6\ISCC.exe')
)
# Builds and signs the per-user installer from the packaged, signed PPAM.
#
# Signing runs inside ISCC (sign tool "plsign"), never on the finished EXE
# afterwards: only then are the uninstaller and the setup engine copy that
# Setup extracts to %TEMP%\is-*.tmp signed too. With an unsigned engine copy,
# Smart App Control stops Setup with "Error 4551: An Application Control
# policy has blocked this file" (seen with the first 1.5.1 installer).
Set-StrictMode -Version Latest
$ErrorActionPreference = 'Stop'
Add-Type -AssemblyName System.IO.Compression.FileSystem

$repoRoot = Split-Path -Parent $PSScriptRoot
$updateSource = Get-Content -LiteralPath (Join-Path $repoRoot 'src\vba\Mod08_Update.bas') -Raw -Encoding utf8
if ($updateSource -notmatch 'PL_TOOLS_VERSION As String = "(\d+\.\d+\.\d+)"') { throw 'PL_TOOLS_VERSION not found.' }
$version = $Matches[1]
$tag = 'v' + $version.Replace('.', '_')
$setupScript = Join-Path $repoRoot 'installer\setup.iss'
$setupSource = Get-Content -LiteralPath $setupScript -Raw -Encoding utf8
if ($setupSource -notmatch '(?m)^#define MyAppVersion "([^"]+)"' -or $Matches[1] -cne $version) { throw "installer\setup.iss MyAppVersion does not match PL_TOOLS_VERSION $version." }
if ($setupSource -notmatch '(?m)^SignTool=plsign\s*$' -or $setupSource -notmatch '(?m)^SignedUninstaller=yes\s*$') { throw 'installer\setup.iss must sign through SignTool=plsign with SignedUninstaller=yes.' }

if (-not $SignToolPath) { throw 'signtool.exe not found: pass -SignToolPath or set PLTOOLS_SIGNTOOL.' }
foreach ($tool in $IsccPath, $SignToolPath) { if (-not (Test-Path -LiteralPath $tool)) { throw "Not found: $tool" } }

# Input: the packaged PPAM must carry VBA signature parts.
$ppam = Join-Path $repoRoot "release\PLToolsPPTAddin-v$version.ppam"
if (-not (Test-Path -LiteralPath $ppam)) { throw "Packaged add-in not found: $ppam (run Package-SignedAddin.ps1 first)." }
$zip = [IO.Compression.ZipFile]::OpenRead($ppam)
try { $sigParts = @($zip.Entries | Where-Object { $_.FullName -like 'ppt/vbaProjectSignature*.bin' -and $_.Length -gt 0 }) } finally { $zip.Dispose() }
if ($sigParts.Count -eq 0) { throw "$ppam has no VBA signature part." }

# Spaces are not allowed in the sign tool name; the command uses $f for the file.
$signCommand = "$SignToolPath sign /s my /sha1 $CertThumbprint /fd sha256 /tr $TimestampUrl /td sha256 `$f"
if ($SignToolPath -match '\s') { $signCommand = '$q' + $SignToolPath + '$q' + $signCommand.Substring($SignToolPath.Length) }
$output = & $IsccPath "/Splsign=$signCommand" $setupScript 2>&1 | Out-String
$exitCode = $LASTEXITCODE
Write-Host $output
if ($exitCode -ne 0) { throw "ISCC failed with exit code $exitCode." }

# Both the uninstaller/engine image and the Setup EXE must have gone through the sign tool.
$signedCount = ([regex]::Matches($output, 'Successfully signed:')).Count
if ($output -notmatch 'uninst\.e32' -or $signedCount -lt 2) { throw "Expected the sign tool to sign the uninstaller and Setup; it reported $signedCount signed file(s)." }

$exe = Join-Path $repoRoot "build\installer\App03_PLToolsPPTAddin_Setup_$tag.exe"
$sig = Get-AuthenticodeSignature -LiteralPath $exe
if ($sig.Status -ne 'Valid') { throw "Installer signature is $($sig.Status)." }
if ($sig.SignerCertificate.Thumbprint -ne $CertThumbprint.ToUpperInvariant()) { throw 'Installer is signed with an unexpected certificate.' }
if ($null -eq $sig.TimeStamperCertificate) { throw 'Installer signature has no timestamp.' }

$hash = (Get-FileHash -LiteralPath $exe -Algorithm SHA256).Hash.ToLowerInvariant()
Write-Host "Installer: $exe"
Write-Host "SHA-256:   $hash"
Write-Host 'Signed in ISCC (uninstaller, setup engine copy, Setup). Not installed or published.'
