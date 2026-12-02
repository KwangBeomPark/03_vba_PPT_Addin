# ============================================================================
# Test-Icons.ps1
# Verifies that every imageMso used by the ribbon names a real Office icon.
# An unknown imageMso renders as a blank icon with no error, so this is the only
# way to catch one short of eyeballing every menu.
#
# GetImageMso answers E_INVALIDARG for an unknown name. For a known name it
# still fails out of process (the returned IPictureDisp cannot be marshalled to
# PowerShell), so any other failure means the icon exists.
# ============================================================================

[CmdletBinding()]
param(
    [string]$RibbonPath
)

$ErrorActionPreference = 'Stop'

$repositoryRoot = Split-Path -Parent $PSScriptRoot
if (-not $RibbonPath) { $RibbonPath = Join-Path $repositoryRoot 'src\ribbon\ribbonManu.xml' }
$ribbonPath = $RibbonPath
$notesPath = Join-Path $repositoryRoot 'src\vba\Mod07_NotesEmail.bas'

[xml]$ribbonXml = Get-Content -LiteralPath $ribbonPath -Raw -Encoding utf8
$icons = New-Object System.Collections.Generic.SortedSet[string]
foreach ($node in $ribbonXml.SelectNodes('//*[@imageMso]')) {
    [void]$icons.Add($node.Attributes['imageMso'].Value)
}
# Icons emitted at run time by dynamicMenu content builders.
$notesSource = Get-Content -LiteralPath $notesPath -Raw -Encoding utf8
foreach ($match in [regex]::Matches($notesSource, 'imageMso=""([A-Za-z0-9_]+)""')) {
    [void]$icons.Add($match.Groups[1].Value)
}

# PowerPoint is single-instance: New-Object would attach to the user's session
# and the Quit below would close it.
if (Get-Process -Name POWERPNT -ErrorAction SilentlyContinue) {
    throw 'PowerPoint is running; close it before running this test.'
}

$E_INVALIDARG = -2147024809

# Outcome of one GetImageMso call: 'ok' (no error), 'invalid' (E_INVALIDARG),
# or the HRESULT of any other failure.
function Get-IconOutcome {
    param($Application, [string]$Name)
    try {
        [void]$Application.CommandBars.GetImageMso($Name, 16, 16)
        return 'ok'
    }
    catch {
        $exception = $_.Exception
        while ($exception.InnerException) { $exception = $exception.InnerException }
        if ($exception.HResult -eq $E_INVALIDARG) { return 'invalid' }
        return ('0x{0:X8}' -f $exception.HResult)
    }
}

$invalid = New-Object System.Collections.Generic.List[string]
$ppt = $null
$pres = $null
try {
    $ppt = New-Object -ComObject PowerPoint.Application
    $ppt.Visible = -1
    $pres = $ppt.Presentations.Add(-1)

    # Controls: a real icon and a made-up name must give different, stable
    # outcomes, or every icon would pass (for example while PowerPoint is busy
    # and rejects calls). Any icon whose outcome matches neither is an error.
    $validOutcome = Get-IconOutcome -Application $ppt -Name 'Bold'
    $unknownOutcome = Get-IconOutcome -Application $ppt -Name 'PLToolsNoSuchIcon'
    Write-Host "Controls: Bold -> $validOutcome, PLToolsNoSuchIcon -> $unknownOutcome"
    if ($unknownOutcome -ne 'invalid' -or $validOutcome -eq 'invalid') {
        throw "GetImageMso did not separate a real icon from an unknown name; the check cannot be trusted."
    }

    Write-Host "=== Validating $($icons.Count) ribbon icon(s) ===" -ForegroundColor Cyan
    foreach ($icon in $icons) {
        $outcome = Get-IconOutcome -Application $ppt -Name $icon
        if ($outcome -eq $validOutcome) {
            Write-Host "  [OK]      $icon" -ForegroundColor Green
        }
        elseif ($outcome -eq 'invalid') {
            Write-Host "  [INVALID] $icon" -ForegroundColor Red
            $invalid.Add($icon)
        }
        else {
            Write-Host "  [ERROR]   $icon ($outcome)" -ForegroundColor Red
            $invalid.Add("$icon ($outcome)")
        }
    }
}
finally {
    if ($pres) {
        try { $pres.Saved = -1; $pres.Close() } catch {}
    }
    if ($ppt) {
        try { $ppt.Quit() } catch {}
        [System.Runtime.Interopservices.Marshal]::ReleaseComObject($ppt) | Out-Null
    }
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
}

if ($invalid.Count -gt 0) {
    throw "Unknown or unverifiable imageMso value(s): $($invalid -join ', ')"
}
Write-Host "All ribbon icons are valid." -ForegroundColor Green
