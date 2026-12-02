# ============================================================================
# Test-RibbonKeytips.ps1
# Reads the keytips PowerPoint actually assigned to the PL Tools ribbon controls
# through UI Automation and compares them with ribbonManu.xml. Office silently
# renames a keytip that collides with a built-in or another add-in's keytip, so
# the XML alone does not prove what users will see.
#
# Read-only: sends no keystrokes and does not change focus. PowerPoint must be
# closed; the script starts its own instance, where only the build under test
# should auto-load (run Register-Addin.ps1 first).
#
# Only controls visible on the ribbon surface can be read; menu items appear in
# the UI Automation tree only while their menu is open.
# ============================================================================

[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'

$repositoryRoot = Split-Path -Parent $PSScriptRoot
[xml]$ribbonXml = Get-Content -LiteralPath (Join-Path $repositoryRoot 'src\ribbon\ribbonManu.xml') -Raw -Encoding utf8

# Expected keytips for labelled controls placed directly in a Home-tab group.
$expected = [ordered]@{}
foreach ($node in $ribbonXml.SelectNodes("//*[local-name()='tab'][@idMso='TabHome']//*[@keytip][@label]")) {
    $ancestorMenu = $node.SelectSingleNode("ancestor::*[local-name()='menu' or local-name()='dynamicMenu']")
    if ($null -eq $ancestorMenu) {
        $expected[$node.Attributes['label'].Value] = $node.Attributes['keytip'].Value
    }
}

# Controls whose label comes from a callback, with every name that callback can
# return (regular expressions). A new getLabel control must be added here.
$dynamicLabelPatterns = @{
    'GetLabel_HomeUpdate' = '^(?:Check Updates|Update v\d+\.\d+\.\d+)$'
}
$dynamicExpected = New-Object System.Collections.Generic.List[object]
$setupFailures = New-Object System.Collections.Generic.List[string]
foreach ($node in $ribbonXml.SelectNodes("//*[local-name()='tab'][@idMso='TabHome']//*[@keytip][@getLabel]")) {
    if ($null -ne $node.SelectSingleNode("ancestor::*[local-name()='menu' or local-name()='dynamicMenu']")) { continue }
    $callback = $node.Attributes['getLabel'].Value
    if (-not $dynamicLabelPatterns.ContainsKey($callback)) {
        $setupFailures.Add("Home-tab control '$($node.Attributes['id'].Value)' uses getLabel '$callback', which has no label pattern in this script.")
        continue
    }
    $dynamicExpected.Add([pscustomobject]@{ Id = $node.Attributes['id'].Value; Pattern = $dynamicLabelPatterns[$callback]; Keytip = $node.Attributes['keytip'].Value })
}

if (Get-Process -Name POWERPNT -ErrorAction SilentlyContinue) {
    throw 'PowerPoint is running; close it before running this test.'
}

Add-Type -AssemblyName UIAutomationClient
Add-Type -AssemblyName UIAutomationTypes

$ppt = $null
$pres = $null
$failures = New-Object System.Collections.Generic.List[string]
foreach ($message in $setupFailures) { $failures.Add($message) }
try {
    $ppt = New-Object -ComObject PowerPoint.Application
    $ppt.Visible = -1
    $pres = $ppt.Presentations.Add(-1)
    Start-Sleep -Seconds 4

    $loaded = @()
    foreach ($addin in $ppt.AddIns) {
        if ($addin.Loaded -and $addin.Name -like '*PLTools*') { $loaded += $addin.Name }
    }
    Write-Host "Loaded PL Tools add-in(s): $($loaded -join ', ')"
    if ($loaded.Count -ne 1) { $failures.Add("Expected exactly one PL Tools add-in to be loaded, found $($loaded.Count).") }

    $frame = [System.Windows.Automation.AutomationElement]::RootElement.FindFirst(
        [System.Windows.Automation.TreeScope]::Children,
        (New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::ClassNameProperty, 'PPTFrameClass')))
    if ($null -eq $frame) { throw 'PowerPoint frame window was not found in the UI Automation tree.' }

    Write-Host "=== Home-tab keytips (expected vs. assigned by Office) ===" -ForegroundColor Cyan
    foreach ($label in $expected.Keys) {
        $element = $null
        # Edit boxes are exposed without the label's trailing colon.
        foreach ($name in @($label, $label.TrimEnd(':'))) {
            $condition = New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::NameProperty, $name)
            $element = $frame.FindFirst([System.Windows.Automation.TreeScope]::Descendants, $condition)
            if ($null -ne $element) { break }
        }
        $want = $expected[$label]
        if ($null -eq $element) {
            Write-Host ("  [MISSING] {0,-20} expected {1}" -f $label, $want) -ForegroundColor Red
            $failures.Add("Ribbon control '$label' was not found on the Home tab.")
            continue
        }
        $accessKey = $element.Current.AccessKey
        # Office reports the whole sequence with the control's keytip as the last
        # step, letters space-separated: "Alt, H, Y F" is keytip YF on the Home tab.
        $assigned = ((($accessKey -split ',') | Select-Object -Skip 2) -join '') -replace '\s', ''
        if ($assigned -eq $want) {
            Write-Host ("  [OK]      {0,-20} {1,-4} ({2})" -f $label, $want, $accessKey) -ForegroundColor Green
        }
        else {
            Write-Host ("  [CHANGED] {0,-20} expected {1}, Office shows '{2}'" -f $label, $want, $accessKey) -ForegroundColor Red
            $failures.Add("Keytip for '$label' is '$accessKey', expected Alt, H, $($want.ToCharArray() -join ' ').")
        }
    }

    # Callback labels: find the one control whose name matches the pattern.
    $buttonCondition = New-Object System.Windows.Automation.PropertyCondition([System.Windows.Automation.AutomationElement]::ControlTypeProperty, [System.Windows.Automation.ControlType]::Button)
    $buttons = $frame.FindAll([System.Windows.Automation.TreeScope]::Descendants, $buttonCondition)
    foreach ($entry in $dynamicExpected) {
        $matched = @($buttons | Where-Object { $_.Current.Name -match $entry.Pattern })
        if ($matched.Count -ne 1) {
            Write-Host ("  [MISSING] {0,-20} expected {1} ({2} matches)" -f $entry.Id, $entry.Keytip, $matched.Count) -ForegroundColor Red
            $failures.Add("Ribbon control '$($entry.Id)' was found $($matched.Count) times on the Home tab; expected once.")
            continue
        }
        $accessKey = $matched[0].Current.AccessKey
        $assigned = ((($accessKey -split ',') | Select-Object -Skip 2) -join '') -replace '\s', ''
        if ($assigned -eq $entry.Keytip) {
            Write-Host ("  [OK]      {0,-20} {1,-4} ({2}, '{3}')" -f $entry.Id, $entry.Keytip, $accessKey, $matched[0].Current.Name) -ForegroundColor Green
        }
        else {
            Write-Host ("  [CHANGED] {0,-20} expected {1}, Office shows '{2}'" -f $entry.Id, $entry.Keytip, $accessKey) -ForegroundColor Red
            $failures.Add("Keytip for '$($entry.Id)' is '$accessKey', expected Alt, H, $($entry.Keytip.ToCharArray() -join ' ').")
        }
    }
}
finally {
    if ($pres) { try { $pres.Saved = -1; $pres.Close() } catch {} }
    if ($ppt) {
        try { $ppt.Quit() } catch {}
        [System.Runtime.Interopservices.Marshal]::ReleaseComObject($ppt) | Out-Null
    }
    [System.GC]::Collect()
    [System.GC]::WaitForPendingFinalizers()
}

if ($failures.Count -gt 0) {
    $failures | ForEach-Object { Write-Error $_ -ErrorAction Continue }
    throw "Keytip check failed: $($failures.Count) issue(s)."
}
Write-Host 'All Home-tab keytips are assigned as declared.' -ForegroundColor Green
