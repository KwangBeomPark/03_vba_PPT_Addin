[CmdletBinding()]
param()

$ErrorActionPreference = 'Stop'

$repositoryRoot = Split-Path -Parent $PSScriptRoot
$vbaRoot = Join-Path $repositoryRoot 'src\vba'
$ribbonPath = Join-Path $repositoryRoot 'src\ribbon\ribbonManu.xml'
$failures = New-Object System.Collections.Generic.List[string]

function Assert-Check {
    param(
        [bool]$Condition,
        [string]$Message
    )

    if (-not $Condition) {
        $script:failures.Add($Message)
    }
}

# Body of one VBA procedure, bounded by its own End Sub/End Function, so a
# pattern cannot be satisfied by a later procedure in the same module.
function Get-ProcedureBody {
    param(
        [string]$Source,
        [string]$Name
    )

    $match = [regex]::Match($Source, '(?ims)^\s*(?:Public\s+|Private\s+)?(?:Sub|Function)\s+' + [regex]::Escape($Name) + '\b(.*?)^\s*End\s+(?:Sub|Function)\b')
    if ($match.Success) { return $match.Groups[1].Value }
    return $null
}

# VBA source with comments removed, so a check cannot be satisfied by a
# commented-out line. A ' starts a comment only outside a "string" literal.
function Remove-VbaComments {
    param([string]$Source)

    if ($null -eq $Source) { return $null }
    $lines = $Source -split "\r?\n"
    $result = foreach ($line in $lines) {
        $inString = $false
        $cut = $line.Length
        for ($i = 0; $i -lt $line.Length; $i++) {
            $ch = $line[$i]
            if ($ch -eq '"') { $inString = -not $inString }
            elseif ($ch -eq "'" -and -not $inString) { $cut = $i; break }
        }
        $line.Substring(0, $cut)
    }
    return ($result -join "`r`n")
}

# Executable body of one procedure (comments removed).
function Get-ProcedureCode {
    param([string]$Source, [string]$Name)
    return Remove-VbaComments (Get-ProcedureBody -Source $Source -Name $Name)
}

try {
    [xml]$ribbonXml = Get-Content -LiteralPath $ribbonPath -Raw -Encoding utf8
}
catch {
    throw "Ribbon XML could not be parsed: $($_.Exception.Message)"
}

$vbaFiles = @(Get-ChildItem -LiteralPath $vbaRoot -File | Where-Object { $_.Extension -in '.bas', '.cls' } | Sort-Object Name)
# Build-Addin.ps1 must import the same set, or a class module is left out of the add-in.
Assert-Check ((Get-Content -LiteralPath (Join-Path $PSScriptRoot 'Build-Addin.ps1') -Raw) -match "Where-Object \{ \`$_\.Extension -in '\.bas', '\.cls' \}") 'Build-Addin.ps1 must import class modules (.cls) as well as .bas modules.'
Assert-Check ($vbaFiles.Count -gt 0) 'No VBA modules were found.'

$allVbaSource = ''
foreach ($file in $vbaFiles) {
    $source = Get-Content -LiteralPath $file.FullName -Raw -Encoding utf8
    $allVbaSource += $source + [Environment]::NewLine
    $baseName = [System.IO.Path]::GetFileNameWithoutExtension($file.Name)
    Assert-Check ($source -match "(?m)^Attribute VB_Name = `"$baseName`"\s*$") "$($file.Name) is missing Attribute VB_Name = `"$baseName`"."
    Assert-Check ($source -match '(?m)^Option Explicit\s*$') "$($file.Name) is missing Option Explicit."
    # VBA only accepts module-level code (variables, Const, Declare, Type,
    # Enum) before the first procedure; any line outside a procedure after
    # that stops the whole project from compiling.
    $codeLines = (Remove-VbaComments $source) -split "`r?`n"
    $procStart = '^\s*(?:(?:Public|Private|Friend)\s+)?(?:Static\s+)?(?:Sub|Function|Property)\s'
    $procEnd = '^\s*End\s+(?:Sub|Function|Property)\b'
    $seenProc = $false
    $inProc = $false
    for ($i = 0; $i -lt $codeLines.Count; $i++) {
        $line = $codeLines[$i]
        if ($inProc) {
            if ($line -match $procEnd) { $inProc = $false }
        } elseif ($line -match $procStart) {
            $seenProc = $true
            $inProc = $true
        } elseif ($seenProc) {
            # #If/#Else/#End If/#Const and Rem comments may stand anywhere.
            Assert-Check ($line.Trim() -eq '' -or $line -match '^\s*#' -or $line -match '^\s*Rem(?:\s|$)') "$($file.Name) line $($i + 1): code outside a procedure after the first procedure does not compile in VBA: $($line.Trim())"
        }
    }
    Assert-Check (-not $inProc) "$($file.Name): a procedure has no End Sub/Function/Property."
}

$callbackAttributes = @('onLoad', 'onAction', 'getText', 'onChange', 'getPressed', 'getLabel', 'getSupertip', 'getVisible', 'getEnabled', 'getImage', 'getContent')
$callbacks = New-Object System.Collections.Generic.HashSet[string]([System.StringComparer]::OrdinalIgnoreCase)
foreach ($node in $ribbonXml.SelectNodes('//*')) {
    foreach ($attribute in $node.Attributes) {
        if ($callbackAttributes -contains $attribute.Name) {
            [void]$callbacks.Add($attribute.Value)
        }
    }
}

foreach ($callback in $callbacks) {
    # Office can only invoke a Public (or default-visibility) procedure, so a
    # Private declaration must not satisfy the check.
    $pattern = '(?im)^\s*(?:Public\s+)?(?:Sub|Function)\s+' + [regex]::Escape($callback) + '\b'
    Assert-Check ($allVbaSource -match $pattern) "Ribbon callback '$callback' has no matching public VBA procedure."

    $privatePattern = '(?im)^\s*Private\s+(?:Sub|Function)\s+' + [regex]::Escape($callback) + '\b'
    Assert-Check (-not ($allVbaSource -match $privatePattern)) "Ribbon callback '$callback' is declared Private; Office cannot invoke it."
}

# RibbonX static and dynamic forms of the same property are mutually exclusive.
# Office can reject the whole customUI part when both are present, leaving all
# custom groups hidden without a useful error message.
$dynamicStaticPairs = @{
    getEnabled   = 'enabled'
    getImage     = 'image'
    getLabel     = 'label'
    getPressed   = 'pressed'
    getScreentip = 'screentip'
    getSupertip  = 'supertip'
    getText      = 'text'
    getVisible   = 'visible'
}
foreach ($node in $ribbonXml.SelectNodes('//*')) {
    foreach ($dynamicName in $dynamicStaticPairs.Keys) {
        $staticName = $dynamicStaticPairs[$dynamicName]
        if ($node.Attributes[$dynamicName] -and $node.Attributes[$staticName]) {
            $controlId = if ($node.Attributes['id']) { $node.Attributes['id'].Value } else { $node.LocalName }
            Assert-Check $false "Ribbon control '$controlId' defines both '$staticName' and '$dynamicName'."
        }
    }
}

# Control ids must be unique, otherwise the ribbon silently drops a control.
$controlIds = @()
foreach ($node in $ribbonXml.SelectNodes('//*')) {
    $idAttribute = $node.Attributes['id']
    if ($idAttribute) { $controlIds += $idAttribute.Value }
}
$duplicateIds = $controlIds | Group-Object | Where-Object { $_.Count -gt 1 } | ForEach-Object { $_.Name }
Assert-Check ($duplicateIds.Count -eq 0) "Ribbon XML has duplicate control id(s): $($duplicateIds -join ', ')."

# dynamicMenu buttons are generated at runtime, not declared in the XML. Their
# ids live in a VBA constant so they can still be reconciled with the routing.
foreach ($match in [regex]::Matches($allVbaSource, '(?im)^\s*Private\s+Const\s+c[A-Z0-9_]*BUTTON_IDS\s+As\s+String\s*=\s*"([^"]+)"')) {
    $controlIds += ($match.Groups[1].Value -split ',' | ForEach-Object { $_.Trim() })
}

# Every id routed by a Select Case control.Id must still be declared somewhere.
$routedIds = [regex]::Matches($allVbaSource, '(?im)^\s*Case\s+"(btn|tgl|txt|mnu|lbl|box|sep|grp)[A-Za-z0-9_]*"') |
    ForEach-Object { $_.Value -replace '(?is)^\s*Case\s+"', '' -replace '"\s*$', '' } |
    Sort-Object -Unique
foreach ($routedId in $routedIds) {
    Assert-Check ($controlIds -contains $routedId) "VBA routes control id '$routedId' that is neither in the ribbon XML nor generated by a dynamicMenu."
}

# An invalid or empty imageMso renders as a blank icon with no error, so at
# least catch the empty/malformed case and inventory the rest for eyeballing.
$imageMsoValues = @()
foreach ($node in $ribbonXml.SelectNodes('//*')) {
    $imageAttribute = $node.Attributes['imageMso']
    if ($imageAttribute) {
        $imageMsoValues += $imageAttribute.Value
        Assert-Check ($imageAttribute.Value -match '^[A-Za-z][A-Za-z0-9_]*$') "Control '$($node.Attributes['id'].Value)' has a malformed imageMso: '$($imageAttribute.Value)'."
    }
}

# One icon per control: a reused imageMso makes neighbouring commands look alike.
$duplicateIcons = $imageMsoValues | Group-Object | Where-Object { $_.Count -gt 1 } | ForEach-Object { $_.Name }
Assert-Check ($duplicateIcons.Count -eq 0) "Ribbon XML reuses imageMso value(s): $($duplicateIcons -join ', ')."

# Every interactive control needs a keytip that is well-formed and unambiguous in
# its scope (the enclosing menu, or the tab). A keytip that is a prefix of a
# sibling's keytip can never be typed.
$keytipControlNames = @('control', 'button', 'toggleButton', 'menu', 'dynamicMenu', 'editBox', 'comboBox', 'dropDown', 'splitButton', 'gallery', 'checkBox')
$keytipScopes = @{}
foreach ($node in $ribbonXml.SelectNodes('//*')) {
    if ($keytipControlNames -notcontains $node.LocalName) { continue }
    $controlId = if ($node.Attributes['id']) { $node.Attributes['id'].Value } else { $node.LocalName }
    $keytipAttribute = $node.Attributes['keytip']
    # Office shows a key tip only for the arrow of a split button (its menu); one
    # on the split button or on its main button is ignored, so the menu has to
    # start with the action of the main button.
    if ($node.LocalName -eq 'splitButton' -or $node.ParentNode.LocalName -eq 'splitButton' -and $node.LocalName -ne 'menu') {
        Assert-Check (-not $keytipAttribute) "Ribbon control '$controlId' has a keytip that Office ignores; put it on the menu of the split button."
        continue
    }
    if (-not $keytipAttribute) {
        Assert-Check $false "Ribbon control '$controlId' has no keytip."
        continue
    }
    $keytip = $keytipAttribute.Value
    Assert-Check ($keytip -cmatch '^[A-Z0-9]{1,3}$') "Ribbon control '$controlId' has a malformed keytip '$keytip' (1-3 uppercase letters or digits)."

    $scopeNode = $node.ParentNode
    while ($scopeNode -and @('menu', 'dynamicMenu', 'tab') -notcontains $scopeNode.LocalName) { $scopeNode = $scopeNode.ParentNode }
    $scopeKey = if ($scopeNode -and $scopeNode.Attributes['id']) { $scopeNode.Attributes['id'].Value } elseif ($scopeNode -and $scopeNode.Attributes['idMso']) { $scopeNode.Attributes['idMso'].Value } else { 'root' }
    if (-not $keytipScopes.ContainsKey($scopeKey)) { $keytipScopes[$scopeKey] = New-Object System.Collections.Generic.List[object] }
    $keytipScopes[$scopeKey].Add([pscustomobject]@{ Id = $controlId; Keytip = $keytip })
}
foreach ($scopeKey in $keytipScopes.Keys) {
    $entries = $keytipScopes[$scopeKey]
    for ($i = 0; $i -lt $entries.Count; $i++) {
        for ($j = $i + 1; $j -lt $entries.Count; $j++) {
            $a = $entries[$i]; $b = $entries[$j]
            Assert-Check (-not ($a.Keytip.StartsWith($b.Keytip) -or $b.Keytip.StartsWith($a.Keytip))) "Keytips collide in '$scopeKey': '$($a.Id)'=$($a.Keytip) and '$($b.Id)'=$($b.Keytip)."
        }
    }
}

# Names that Office knows but draws as an empty space (seen on the real ribbon,
# 2026-12-26); Test-Icons.ps1 cannot tell them from real icons.
$blankIcons = @('FontSize', 'NumberFormatsDialog', 'FontSizeGallery', 'FontsGallery', 'FontsMenu', 'CharacterFormatting', 'FormatFontDialog')
foreach ($node in $ribbonXml.SelectNodes('//*[@imageMso]')) {
    Assert-Check ($blankIcons -notcontains $node.GetAttribute('imageMso')) "Ribbon control '$($node.GetAttribute('id'))' uses '$($node.GetAttribute('imageMso'))', which Office draws blank."
}

# The collapsed Send via Notes menu and the buttons it generates must share an icon.
$notesMenuNode = $ribbonXml.SelectSingleNode("//*[local-name()='dynamicMenu'][@id='mnuSendViaNotes']")
if ($notesMenuNode) {
    $notesSourceForIcon = Get-Content -LiteralPath (Join-Path $vbaRoot 'Mod07_NotesEmail.bas') -Raw -Encoding utf8
    $menuIcon = $notesMenuNode.Attributes['imageMso'].Value
    Assert-Check ($notesSourceForIcon -match ('imageMso=""' + [regex]::Escape($menuIcon) + '""')) "Send via Notes menu uses imageMso '$menuIcon' but its generated buttons use a different one."
}

$imageExportSource = Get-Content -LiteralPath (Join-Path $vbaRoot 'Mod03_ImgSave.bas') -Raw -Encoding utf8
Assert-Check ($imageExportSource -notmatch '(?im)^\s*Kill\b') 'Image export must not delete prior exports with Kill.'
Assert-Check ($imageExportSource -notmatch '\bSaveAs\b') 'Image export must not SaveAs the active presentation.'
Assert-Check ($imageExportSource -match 'CreateUniqueExportFolder') 'Image export must create a unique run folder.'
Assert-Check ($imageExportSource -match '(?im)^\s*Public\s+Sub\s+CopyCurrentSlideAsPng\b') 'Copy Slide as PNG command is missing.'
Assert-Check ($imageExportSource -match 'SetClipboardData\(cCF_BITMAP, hBitmap\)') 'Copy Slide as PNG must place a CF_BITMAP for classic applications.'
Assert-Check ($imageExportSource -match 'RegisterClipboardFormatW\(StrPtr\("PNG"\)\)') 'Copy Slide as PNG must also place the registered PNG clipboard format.'
Assert-Check ($imageExportSource -match 'If clipboardOpen Then CloseClipboard') 'The clipboard must be closed on every exit path.'
Assert-Check ($null -ne $ribbonXml.SelectSingleNode("//*[local-name()='button'][@id='btnCopySlidePng'][@onAction='OnAction_CopySlidePng']")) 'Copy Slide as PNG ribbon button is missing.'
$copySlideHandler = Get-ProcedureCode -Source (Get-Content -LiteralPath (Join-Path $vbaRoot 'Mod_RibbonState.bas') -Raw -Encoding utf8) -Name 'OnAction_CopySlidePng'
# Copy Slide, Send to me and Export Images share the Send group's Slide Width
# (g_lWidth); there is no separate clipboard width setting.
Assert-Check (($null -ne $copySlideHandler) -and
              ($copySlideHandler -match '(?im)^\s*(?:Call\s+)?CopyCurrentSlideAsPng\s*(?:\(\s*(?:g_lWidth)?\s*\))?\s*$')) 'Copy Slide must call CopyCurrentSlideAsPng with no width or with g_lWidth.'
Assert-Check ((Get-ProcedureCode -Source $imageExportSource -Name 'CopyCurrentSlideAsPng') -match '(?m)^\s*clipWidth\s*=\s*g_lWidth\s*$') 'CopyCurrentSlideAsPng must default to the Send group Slide Width (g_lWidth).'
Assert-Check ($null -eq $ribbonXml.SelectSingleNode("//*[@id='txtClipboardExportWidth']")) 'The removed Clipboard Width box is back in the ribbon.'
# Office treats a single & in a label as a mnemonic ("Add Title & Divider" showed
# as "Add Title _Divider"); a literal ampersand must be written &&.
foreach ($node in $ribbonXml.SelectNodes('//*[@label]')) {
    $oddRun = [regex]::Matches($node.GetAttribute('label'), '&+') | Where-Object { $_.Length % 2 -eq 1 }
    Assert-Check ($null -eq $oddRun) "Ribbon label '$($node.GetAttribute('label'))' ($($node.GetAttribute('id'))) has a single '&'; write '&&' to show an ampersand."
}
Assert-Check ($null -eq $ribbonXml.SelectSingleNode("//*[@id='txtAdditionalRecipients']")) 'The removed Additional To box is back in the ribbon.'
Assert-Check ($allVbaSource -notmatch '(?i)AdditionalRecipients') 'Additional To was removed; no VBA may read or write AdditionalRecipients.'
Assert-Check ($null -eq $ribbonXml.SelectSingleNode("//*[@id='txtTitleFontSize']")) 'Title Size moved to PL Tools > Add Title; the Developer tab box must stay removed.'
Assert-Check ($null -ne $ribbonXml.SelectSingleNode("//*[local-name()='menu'][@id='mnuTemplate']/*[local-name()='menu'][@id='mnuTitleSettings']/*[local-name()='menu'][@id='mnuTitleSize']")) 'PL Tools > Add Title must contain the Title Size menu.'

$templateSource = Get-Content -LiteralPath (Join-Path $vbaRoot 'Mod04_Template.bas') -Raw -Encoding utf8
$settingsSource = Get-Content -LiteralPath (Join-Path $vbaRoot 'Mod05_Settings.bas') -Raw -Encoding utf8
Assert-Check ($templateSource -match 'CreateBackupCopyBeforeClear') 'Clear Below Title Line must create a backup copy before deletion.'
Assert-Check ($templateSource -notmatch 'CustomLayout\.Shapes') 'Clear Below Title Line must not infer a separator from layout shapes.'
Assert-Check ($templateSource -notmatch 'SlideMaster\.Shapes') 'Clear Below Title Line must not infer a separator from master shapes.'
Assert-Check ($templateSource -match 'DeleteSecurityStamps') 'Security stamp cleaner is missing.'
Assert-Check ($templateSource -match 'IsSecurityStampShape') 'Security stamp shape/text detector is missing.'
Assert-Check ($templateSource -match 'IsInStampBand') 'Security stamp text match must be constrained to the stamp band.'
Assert-Check ($templateSource -match 'TitleSeparatorTop') 'Stamp band must be measured against the title separator line.'
Assert-Check ($templateSource -match 'Left\$\(shp\.Name, Len\(cSHAPE_SECURITY_STAMP\)\)') 'Security stamp name match must use the PL Tools prefix, not an exact name.'
Assert-Check ($templateSource -match 'ApplyWholeSlidesPageNumbers') 'Whole Slides page-number mode is missing.'
Assert-Check ($templateSource -match 'ApplySectionSlidePageNumbers') 'Section / Slide page-number mode is missing.'
Assert-Check ($templateSource -match 'StartsWithText\(sectionName, "App_"\)') 'Appendix detection must use the explicit App_ prefix.'
Assert-Check ($templateSource -match 'previousAppendixKind') 'Adjacent appendix sections of the same type must share a running page counter.'
Assert-Check ($templateSource -match 'GetAppendixSectionKind') 'App_ and 유첨 sections must be classified separately.'
Assert-Check ($templateSource -match 'GetNormalSectionGroupKey') 'Normal sections need a numeric prefix group key.'
Assert-Check ($templateSource -match 'CountContiguousNormalGroupIncludedSlides') 'Consecutive normal sections with the same numeric key must share a total.'
Assert-Check ($templateSource -match 'CStr\(normalGroupPageNumber\) & " / " & CStr\(normalGroupTotal\)') 'Normal sections must render as current page / logical group total.'
Assert-Check ($templateSource -match 'firstIncludedSlideIndex') 'Section totals must be calculated from the section start after initial skipped slides.'
Assert-Check ($templateSource -notmatch 'GetPageNumberText') 'Legacy section-name character prefix numbering is still present.'
Assert-Check ($settingsSource -match 'Settings_GetSkipFirstSlides') 'Skip First N Slides getter is missing.'
Assert-Check ($settingsSource -match 'Settings_SaveSkipFirstSlides') 'Skip First N Slides setter is missing.'
Assert-Check ($settingsSource -match 'cKEY_SKIP_FIRST_SLIDES As String = "SkipFirstSlides"') 'Skip First N Slides registry key is missing.'
Assert-Check ($null -ne $ribbonXml.SelectSingleNode("//*[local-name()='menu'][@id='mnuSkipFirstSlides'][@getLabel='GetLabel_SkipFirstSlides']")) 'Skip First N Slides dynamic menu is missing.'
Assert-Check ($null -ne $ribbonXml.SelectSingleNode("//*[local-name()='button'][@id='btnPageNumbersWhole'][@label='Page No. : Whole Slides']")) 'Whole Slides page-number button is missing or mislabeled.'
Assert-Check ($null -ne $ribbonXml.SelectSingleNode("//*[local-name()='button'][@id='btnPageNumbersSection'][@label='Page No. : Section / Slide']")) 'Section / Slide page-number button is missing or mislabeled.'
Assert-Check ($null -ne $ribbonXml.SelectSingleNode("//*[local-name()='menuSeparator'][@id='sepTemplateContentTools']")) 'Title/divider tools must be separated from stamp tools.'
Assert-Check ($null -ne $ribbonXml.SelectSingleNode("//*[local-name()='button'][@id='btnClearBelowTitle'][@imageMso='ShapeDownArrow']")) 'Clear Content Below Divider must use its distinct down-arrow icon.'

$fontSource = Get-Content -LiteralPath (Join-Path $vbaRoot 'Mod02_Font.bas') -Raw -Encoding utf8
Assert-Check ($fontSource -match '(?im)^\s*Public\s+Sub\s+ApplyFontToCurrentSlide\b') 'Current-slide font command is missing.'
Assert-Check ($fontSource -match 'ActiveWindow\.View\.Slide') 'Current-slide font command must use the slide being viewed.'
Assert-Check ($fontSource -match 'ActiveWindow\.Selection\.SlideRange\(1\)') 'Current-slide font command must support Slide Sorter selection.'
Assert-Check ($fontSource -match '(?im)^\s*Public\s+Sub\s+ApplyRedSelectedMinus\b') 'ApplyRedSelectedMinus command is missing.'
Assert-Check ($fontSource -match '(?im)^\s*Public\s+Sub\s+ApplyRedSelectedUp\b') 'ApplyRedSelectedUp command is missing.'
Assert-Check ($fontSource -match 'ProcessSelectionForNumberColor') 'Selection number color processor is missing.'
# Red Selected: hyphens in dates, phone numbers and ranges are separators, and
# TextRange2 (Font2) has no Font.Color - it must be colored via Fill.ForeColor.
foreach ($colorWorker in @('ApplyColorToMatchedRanges', 'ApplyColorToMatchedRanges2')) {
    $workerCode = Get-ProcedureCode -Source $fontSource -Name $colorWorker
    Assert-Check ($workerCode -match 'If\s+RedMatchSpan\(') "$colorWorker must filter separator hyphens through RedMatchSpan."
    Assert-Check ($workerCode -match '\.Characters\(spanStart,\s*spanLen\)') "$colorWorker must color the span RedMatchSpan returns."
}
$range2Code = Get-ProcedureCode -Source $fontSource -Name 'ApplyColorToMatchedRanges2'
Assert-Check ($range2Code -match '\.Font\.Fill\.ForeColor\.RGB\s*=\s*colorRGB') 'ApplyColorToMatchedRanges2 must color Font2 text through Fill.ForeColor.'
Assert-Check ($range2Code -notmatch '\.Font\.Color\.') 'ApplyColorToMatchedRanges2 must not use Font.Color, which Font2 does not have.'

# Behavior test: run the real coloring workers (ApplyColorToMatchedRanges and
# ApplyColorToMatchedRanges2), their helpers and the pattern-building code from
# Mod02_Font.bas under VBScript - the same RegExp engine as VBScript.RegExp in
# VBA - against fake text ranges that record which characters were colored and
# with which RGB. The fake TextRange2 font, like Office Font2, has no Color.
# Non-ASCII test text is built from code points because Windows PowerShell 5.1
# reads this BOM-less file in the ANSI codepage.
function Convert-VbaToVbs {
    param([string]$Code)
    $Code = [regex]::Replace($Code, '(?m)^(?:Private|Public)\s+', '')
    $Code = [regex]::Replace($Code, '(?m)\)\s+As\s+\w+\s*$', ')')
    $Code = [regex]::Replace($Code, '\b(ByVal|ByRef)\s+(\w+)\s+As\s+\w+', '$1 $2')
    $Code = [regex]::Replace($Code, '(?m)^(\s*Dim\s+.*)$', { param($m) [regex]::Replace($m.Groups[1].Value, '\s+As\s+\w+', '') })
    # VBScript rejects the loop variable after Next ("Next match").
    $Code = [regex]::Replace($Code, '(?m)^(\s*Next)\s+\w+\s*$', '$1')
    # VBScript has no Like operator; the workers only use it as a digit pre-check.
    $Code = [regex]::Replace($Code, '\b(\w+)\s+Like\s+"\*#\*"', 'HasDigitForTest($1)')
    # VBScript has no $-suffixed string functions (Mid$, ChrW$, Chr$, Left$, ...).
    return [regex]::Replace($Code, '\b(Mid|ChrW|Chr|Left|Right|Trim|LTrim|RTrim|LCase|UCase|Space|String|Hex|Format)\$\(', '$1(')
}
$redLogicFunctions = foreach ($fn in @('ApplyColorToMatchedRanges', 'ApplyColorToMatchedRanges2', 'RedMatchSpan', 'RedRunStart',
                                       'IsAsciiDigitChar', 'IsAsciiLetterChar', 'TrimRedSpanEnd', 'IsRedPUnitChar', 'IsRedRunChar', 'RedNumberToken')) {
    $m = [regex]::Match($fontSource, '(?ims)^(?:Private\s+|Public\s+)?(Function|Sub)\s+' + $fn + '\b.*?^End\s+\1\b')
    Assert-Check $m.Success "Red-number procedure $fn was not found."
    $m.Value
}
$minusPatternCode = [regex]::Match((Get-ProcedureBody -Source $fontSource -Name 'ApplyRedSelectedMinus'), '(?ms)^\s*Dim sDelta As String.*?(?=^\s*Call ProcessSelectionForNumberColor)').Value
$upPatternCode = [regex]::Match((Get-ProcedureBody -Source $fontSource -Name 'ApplyRedSelectedUp'), '(?ms)^\s*Dim sPattern As String.*?(?=^\s*Call ProcessSelectionForNumberColor)').Value
Assert-Check ($minusPatternCode -ne '' -and $upPatternCode -ne '') 'Red Selected pattern construction code was not found.'
# The harness below rebuilds the RegExp itself, so pin the production wiring:
# each command hands its own pattern over, and the processor matches globally.
foreach ($redCommand in @('ApplyRedSelectedMinus', 'ApplyRedSelectedUp')) {
    Assert-Check ((Get-ProcedureCode -Source $fontSource -Name $redCommand) -match '(?m)^\s*Call\s+ProcessSelectionForNumberColor\(sPattern,') "$redCommand must pass its own sPattern to ProcessSelectionForNumberColor."
}
$processorCode = Get-ProcedureCode -Source $fontSource -Name 'ProcessSelectionForNumberColor'
Assert-Check ($processorCode -match '(?m)^\s*reg\.Global\s*=\s*True\s*$') 'ProcessSelectionForNumberColor must match globally (reg.Global = True).'
Assert-Check ($processorCode -match '(?m)^\s*reg\.IgnoreCase\s*=\s*True\s*$') 'ProcessSelectionForNumberColor must ignore case (reg.IgnoreCase = True).'
Assert-Check ($processorCode -match '(?m)^\s*reg\.Pattern\s*=\s*sPattern\s*$') 'ProcessSelectionForNumberColor must use the pattern it was given.'

$cscript = Join-Path $env:SystemRoot 'System32\cscript.exe'
if (-not (Test-Path -LiteralPath $cscript)) {
    Assert-Check $false 'cscript.exe is missing: the Red Selected behavior test cannot run (and VBScript.RegExp would also be missing at run time).'
}
elseif ($minusPatternCode -ne '' -and $upPatternCode -ne '') {
    $down = [string][char]0x2193; $up = [string][char]0x2191; $fwPct = [string][char]0xFF05
    $uMinus = [string][char]0x2212; $delta = [string][char]0x0394; $blackDown = [string][char]0x25BC
    $hangul = [string][char]0xAC00
    # Mode, input, expected colored tokens joined with '|'.
    $redCases = @(
        @('M', '2024-05-01', ''), @('M', '010-1234-5678', ''), @('M', '1-5', ''), @('M', '3%-5%', ''),
        @('M', "3$fwPct-5$fwPct", ''), @('M', 'A-1', ''), @('M', '1,000-2,000', ''),
        @('M', "1-5$down", "5$down"), @('M', "3$fwPct-5$fwPct$down", "5$fwPct$down"),
        @('M', "1-1,234,567$down", "1,234,567$down"), @('M', '-1,234,567', '-1,234,567'),
        @('M', '-15.3%', '-15.3%'), @('M', '-7', '-7'), @('M', "$hangul -5%", '-5%'), @('M', "$hangul-3%", '-3%'),
        @('M', '(-3.2%p)', '-3.2%p'), @('M', "$delta-3.5%p", '-3.5%p'), @('M', 'YoY-5%', '-5%'),
        @('M', 'OPM-0.8%p', '-0.8%p'), @('M', "vs$($uMinus)5%", "$($uMinus)5%"), @('M', "$($uMinus)12.3%", "$($uMinus)12.3%"),
        @('M', "$($blackDown)5.8%", "$($blackDown)5.8%"), @('M', "12.0%$down", "12.0%$down"), @('M', '1,234 -3.2%', '-3.2%'),
        @('M', "4.8%$up", ''), @('U', "1,234,567$up", "1,234,567$up"), @('U', "4.8%$up", "4.8%$up"), @('U', '-5%', ''),
        @('M', 'A-1 ', ''), @('M', 'SKU-5pack', ''), @('M', '1%p-5%p', ''), @('M', 'Q3-5', ''), @('M', 'FY24-5%', '-5%'),
        @('M', '-1% -2%p', '-1%|-2%p'), @('M', "-5 $hangul", '-5'), @('M', '2024-05-01 -3%', '-3%'),
        @('M', '-3%,-5%', '-3%|-5%'), @('M', '3% - 5%', ''), @('M', '1,234 - 3.2%', ''), @('M', "$hangul - 5%", '- 5%'),
        @('M', '-{CR}5%', ''), @('M', '5%{CR}-3%', '-3%'), @('U', "5%{CR}$up", '')
    )
    # The pattern code keeps its own Dim lines, so Option Explicit catches a
    # misspelled variable exactly as the VBA compiler would.
    $vbs = "Option Explicit`r`nDim m_lRecolorCount, m_lRecolorFailCount, gLog`r`n" +
           (Convert-VbaToVbs (($redLogicFunctions -join "`r`n"))) + "`r`n" +
           "Function MinusPatternForTest()`r`n" + (Convert-VbaToVbs $minusPatternCode) + "`r`n    MinusPatternForTest = sPattern`r`nEnd Function`r`n" +
           "Function UpPatternForTest()`r`n" + (Convert-VbaToVbs $upPatternCode) + "`r`n    UpPatternForTest = sPattern`r`nEnd Function`r`n" + @"
Function HasDigitForTest(s)
    Dim r
    Set r = CreateObject("VBScript.RegExp")
    r.Pattern = "[0-9]"
    HasDigitForTest = r.Test(s)
End Function
Class FakeColor
    Public Start, Length
    Public Property Let RGB(v)
        If gLog <> "" Then gLog = gLog & ";"
        gLog = gLog & Start & ":" & Length & ":" & v
    End Property
End Class
Class FakeFill
    Public ForeColor
End Class
Class FakeFont
    Public Color, Fill
End Class
Class FakeChars
    Public Font
End Class
Class FakeRange
    Public Text, IsFont2
    Public Function Characters(st, ln)
        Dim col, fl, fnt, ch
        Set col = New FakeColor: col.Start = st: col.Length = ln
        Set fnt = New FakeFont
        If IsFont2 Then
            Set fl = New FakeFill: Set fl.ForeColor = col
            Set fnt.Color = Nothing: Set fnt.Fill = fl
        Else
            Set fnt.Color = col: Set fnt.Fill = Nothing
        End If
        Set ch = New FakeChars: Set ch.Font = fnt
        Set Characters = ch
    End Function
End Class
Function LogToText(s, logText)
    Dim parts, i, f, out
    out = ""
    If logText <> "" Then
        parts = Split(logText, ";")
        For i = 0 To UBound(parts)
            f = Split(parts(i), ":")
            If out <> "" Then out = out & "|"
            out = out & Replace(Mid(s, CLng(f(0)), CLng(f(1))), vbCr, "{CR}")
            If CLng(f(2)) <> 255 Then out = out & "!wrong-color"
        Next
    End If
    LogToText = out
End Function
Function RunCase(mode, rawText)
    Dim s, reg, r, k, results
    s = Replace(rawText, "{CR}", vbCr)
    Set reg = CreateObject("VBScript.RegExp")
    reg.Global = True: reg.IgnoreCase = True
    If mode = "M" Then reg.Pattern = MinusPatternForTest() Else reg.Pattern = UpPatternForTest()
    results = ""
    For k = 0 To 1
        Set r = New FakeRange: r.Text = s: r.IsFont2 = (k = 1)
        gLog = "": m_lRecolorCount = 0: m_lRecolorFailCount = 0
        If k = 0 Then ApplyColorToMatchedRanges r, reg, 255 Else ApplyColorToMatchedRanges2 r, reg, 255
        If k = 1 Then results = results & vbTab
        results = results & LogToText(s, gLog) & " #" & m_lRecolorCount & "/" & m_lRecolorFailCount
    Next
    RunCase = results
End Function
Dim fso, inF, outF, ln0
Set fso = CreateObject("Scripting.FileSystemObject")
Set inF = fso.OpenTextFile(WScript.Arguments(0), 1, False, -1)
Set outF = fso.CreateTextFile(WScript.Arguments(1), True, True)
Do While Not inF.AtEndOfStream
    ln0 = inF.ReadLine
    outF.WriteLine RunCase(Left(ln0, 1), Mid(ln0, 3))
Loop
outF.Close
"@
    $workDir = Join-Path ([IO.Path]::GetTempPath()) ('PLTools_RedTest_' + [guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $workDir | Out-Null
    try {
        $vbsPath = Join-Path $workDir 'red.vbs'; $inPath = Join-Path $workDir 'in.txt'; $outPath = Join-Path $workDir 'out.txt'
        [IO.File]::WriteAllText($vbsPath, $vbs, [Text.Encoding]::Unicode)
        [IO.File]::WriteAllLines($inPath, [string[]]($redCases | ForEach-Object { $_[0] + ' ' + $_[1] }), [Text.Encoding]::Unicode)
        # Windows PowerShell turns native stderr into a terminating error under
        # 'Stop'; keep it as text so a broken helper is reported, not thrown.
        $savedPreference = $ErrorActionPreference
        $ErrorActionPreference = 'Continue'
        $vbsErrors = (& $cscript //nologo $vbsPath $inPath $outPath 2>&1 | ForEach-Object { "$_" }) -join ' '
        $cscriptExit = $LASTEXITCODE
        $ErrorActionPreference = $savedPreference
        # A runtime error (for example Option Explicit's "Variable is undefined")
        # stops the script with exit code 0, so any VBScript output is a failure.
        if ($vbsErrors.Trim() -ne '') {
            Assert-Check $false "Red Selected behavior test: VBScript reported an error: $vbsErrors"
        }
        if ($cscriptExit -ne 0 -or -not (Test-Path -LiteralPath $outPath)) {
            Assert-Check $false "Red Selected behavior test did not run (cscript exit $cscriptExit): $vbsErrors"
        }
        else {
            $actual = [IO.File]::ReadAllLines($outPath, [Text.Encoding]::Unicode)
            # Each line: TextRange result <TAB> TextRange2 result, each as
            # "colored|tokens #successCount/failCount". Both must color the
            # expected tokens with the given RGB and report no failures.
            for ($i = 0; $i -lt $redCases.Count; $i++) {
                $got = if ($i -lt $actual.Count) { $actual[$i] } else { '<missing>' }
                $tokens = $redCases[$i][2]
                $count = if ($tokens -eq '') { 0 } else { ($tokens -split '\|').Count }
                $expectedLine = "$tokens #$count/0`t$tokens #$count/0"
                Assert-Check ($got -ceq $expectedLine) ("Red Selected {0} on '{1}' gave '{2}' (TextRange <tab> TextRange2), expected '{3}'." -f $redCases[$i][0], $redCases[$i][1], $got, $expectedLine)
            }
        }
    }
    finally {
        Remove-Item -LiteralPath $workDir -Recurse -Force -ErrorAction SilentlyContinue
    }
}

# One Ctrl+Z per command: every document-changing command opens its own undo
# entry, and does so before its first change.
$undoRoutines = @{
    'ApplyFontToAllText'             = @($fontSource, 'ApplyFontToSlide sld')
    'ApplyFontToCurrentSlide'        = @($fontSource, 'ApplyFontToSlide sld')
    'ApplyFontToSlideMasters'        = @($fontSource, 'ApplyFontToShape shp')
    'ProcessSelectionForNumberColor' = @($fontSource, 'ProcessShapeForNumberColor(')
    'AddSlideTitleLine'              = @($templateSource, 'DeleteShapeIfExists sld')
    'ApplySecurityLabel'             = @($templateSource, 'DeleteSecurityStampsFromMasters pres')
    'ClearSecurityLabel'             = @($templateSource, 'DeleteSecurityStamps sld')
    'ApplySectionPageNumbers'        = @($templateSource, 'Call DeleteFooterNumberTextBoxes(pres)')
    'ClearFooterNumberTextBoxes'     = @($templateSource, 'removedCount = DeleteFooterNumberTextBoxes(pres)')
    'ClearBelowTitleLine'            = @($templateSource, 'DeleteShapesBelowY(sld')
}
foreach ($routine in $undoRoutines.Keys) {
    $body = Get-ProcedureBody -Source $undoRoutines[$routine][0] -Name $routine
    $firstChange = $undoRoutines[$routine][1]
    if ($null -eq $body) {
        Assert-Check $false "$routine was not found."
        continue
    }
    $undoPosition = $body.IndexOf('PL_BeginUndoEntry')
    $changePosition = $body.IndexOf($firstChange)
    Assert-Check ($undoPosition -ge 0 -and $changePosition -gt $undoPosition) "$routine must call PL_BeginUndoEntry before '$firstChange'."
}

# Commands that used to finish silently must report a non-blocking result.
foreach ($routine in @('ApplyFontToAllText', 'ApplyFontToCurrentSlide', 'ApplyFontToSlideMasters', 'ProcessSelectionForNumberColor')) {
    Assert-Check ((Get-ProcedureBody -Source $fontSource -Name $routine) -match 'PL_ReportResult') "$routine must report its result with PL_ReportResult."
}
Assert-Check ((Get-ProcedureBody -Source $templateSource -Name 'AddSlideTitleLine') -match 'PL_ReportResult') 'AddSlideTitleLine must report its result with PL_ReportResult.'
# The ribbon has no result label: it widened the Tools group. Results are kept
# as internal text for the live tests only.
Assert-Check ($null -eq $ribbonXml.SelectSingleNode("//*[@id='lblToolStatus']")) 'The removed tool status label is back in the ribbon; it widens the Tools group.'
Assert-Check ($null -eq $ribbonXml.SelectSingleNode("//*[local-name()='labelControl']")) 'The ribbon must not contain a labelControl (status text widens the group).'

$ribbonStateSource = Get-Content -LiteralPath (Join-Path $vbaRoot 'Mod_RibbonState.bas') -Raw -Encoding utf8
Assert-Check ($ribbonStateSource -match 'Call InvalidateSettingsControls') 'Settings changes must invalidate the Apply Font supertips.'
Assert-Check ($ribbonStateSource -notmatch '(?im)^\s*Public\s+Sub\s+OnChange_Subject[^\r\n]*\r?\n\s*If\s+Not\s+bInitialized\s+Then\s+Exit\s+Sub') 'OnChange_Subject must initialize rather than discard the typed subject.'

$commonSource = Get-Content -LiteralPath (Join-Path $vbaRoot 'Mod00_Common.bas') -Raw -Encoding utf8
$mailSource = Get-Content -LiteralPath (Join-Path $vbaRoot 'Mod01_sendingEmail.bas') -Raw -Encoding utf8
$notesSource = Get-Content -LiteralPath (Join-Path $vbaRoot 'Mod07_NotesEmail.bas') -Raw -Encoding utf8
$updateSource = Get-Content -LiteralPath (Join-Path $vbaRoot 'Mod08_Update.bas') -Raw -Encoding utf8
Assert-Check ($commonSource -match 'PL_TryParseLongInRange') 'Bounded long parser is missing.'
Assert-Check ($commonSource -notmatch 'app\.StatusBar') 'PowerPoint has no Application.StatusBar; progress is recorded through RibbonState_SetToolStatus.'
# Office runs macros system DPI aware: without the switch GetCursorPos is scaled
# on a monitor whose scale differs from the one PowerPoint started with.
$cursorCode = Get-ProcedureCode -Source $commonSource -Name 'PL_GetCursorScreenPos'
Assert-Check ($cursorCode -match 'On Error Resume Next\s+windowContext = GetWindowDpiAwarenessContext\(PL_PowerPointWindowHandle\(\)\)\s+If windowContext <> 0 Then previousContext = SetThreadDpiAwarenessContext\(windowContext\)\s+gotPosition = \(GetCursorPos\(pt\) <> 0\)\s+If previousContext <> 0 Then Call SetThreadDpiAwarenessContext\(previousContext\)\s+On Error GoTo 0') 'PL_GetCursorScreenPos must read the mouse position with the PowerPoint window''s DPI awareness and restore the thread right after.'
$cursorCalls = @(Get-ChildItem -LiteralPath $vbaRoot -File | Where-Object { $_.Extension -in '.bas', '.cls' } | ForEach-Object {
    (Remove-VbaComments -Source (Get-Content -LiteralPath $_.FullName -Raw -Encoding utf8)) -split "`r?`n" | Where-Object { $_ -notmatch '^\s*((Public|Private)\s+)?Declare\b' -and $_ -match '\bGetCursorPos\b' }
})
Assert-Check ($cursorCalls.Count -eq 1) 'Only PL_GetCursorScreenPos may call GetCursorPos.'
Assert-Check ($commonSource -match 'app\.StartNewUndoEntry') 'PL_BeginUndoEntry must call Application.StartNewUndoEntry.'
# Measured: status text longer than 25 characters widens Export & Tools and
# makes PowerPoint collapse its own Home-tab groups.
$statusLenMatch = [regex]::Match($commonSource, 'Private Const cMAX_STATUS_LEN As Long = (\d+)')
Assert-Check ($statusLenMatch.Success -and [int]$statusLenMatch.Groups[1].Value -le 25) 'cMAX_STATUS_LEN must exist and be at most 25.'
foreach ($match in [regex]::Matches($allVbaSource, '(?m)PL_(?:ReportResult|UpdateStatusBar)\s+"([^"]*)"')) {
    # PL_UpdateStatusBar strips the legacy "PL Tools: " prefix at run time.
    $literal = $match.Groups[1].Value -replace '^PL Tools: ', ''
    Assert-Check ($literal.Length -le 17) "Status literal '$literal' is too long for the 25-character ribbon label."
}
foreach ($handler in @('OnAction_SendSlides', 'OnAction_SendViaNotes', 'OnAction_ApplyFont', 'OnAction_ApplyFontCurrentSlide', 'OnAction_ApplyFontMasters', 'OnAction_RedSelectedMinus', 'OnAction_RedSelectedUp', 'OnAction_TableLines', 'OnAction_ImgSave', 'OnAction_CopySlidePng', 'OnAction_CheckForUpdates', 'OnAction_Adjust', 'OnAction_AddNumberBadge', 'OnAction_RenumberBadges', 'OnAction_Template')) {
    Assert-Check ((Get-ProcedureBody -Source $ribbonStateSource -Name $handler) -match 'Call BeginCommand') "$handler must clear the previous result with BeginCommand."
}
Assert-Check ($notesSource -match 'keytip=""" & CStr\(slideIndex\)') 'Generated Send via Notes buttons must carry keytips.'
Assert-Check ($mailSource -match 'Mail_AddUnicodeSafeAttachment CDOMessage, sAttachPath') 'PowerPoint attachment must use Unicode-safe MIME headers.'
Assert-Check ($mailSource -match 'Mail_BuildMimeNameParameter\("filename", safeName\)') 'Attachment Content-Disposition must build an RFC 2231 UTF-8 filename parameter.'
Assert-Check ($mailSource -match 'Mail_BuildMimeNameParameter\("name", safeName\)') 'Attachment Content-Type must build an RFC 2231 UTF-8 name parameter.'
Assert-Check ($mailSource -match 'parameterName & "\*=UTF-8') 'Unicode attachment parameters must declare UTF-8 encoding.'
Assert-Check ($mailSource -match 'Mail_PercentEncodeUtf8') 'Attachment file names must be percent-encoded as UTF-8.'
Assert-Check ($notesSource -match 'hasSlideNumbers') 'Notes parser must require an explicit SlideNumbers value.'
Assert-Check ($notesSource -match 'Unknown setting') 'Notes parser must reject unknown keys.'
Assert-Check ($notesSource -match 'NotesEmail_GetDynamicLabel') 'Dynamic notes label function is missing.'
Assert-Check ($notesSource -match 'NotesEmail_BuildSendViaNotesMenu') 'Send via Notes dynamicMenu builder is missing.'
# Checked on the builder's code with comments removed, so a correct
# expression left only in a comment does not count.
$notesMenuCode = Get-ProcedureCode -Source $notesSource -Name 'NotesEmail_BuildSendViaNotesMenu'
Assert-Check ($notesMenuCode -match 'label="""\s*&\s*PL_XmlAttrEncode\(Replace\(NotesEmail_GetDynamicLabel\(slideIndex\),\s*"&",\s*"&&"\)\)') 'dynamicMenu labels must double ampersands and be XML-attribute encoded.'
Assert-Check ($null -ne $ribbonXml.SelectSingleNode("//*[local-name()='dynamicMenu'][@id='mnuSendViaNotes']")) 'Send via Notes must be a dynamicMenu so its labels refresh on drop.'
Assert-Check ($null -ne $ribbonXml.SelectSingleNode("//*[local-name()='dynamicMenu'][@id='mnuSendViaNotes'][@invalidateContentOnDrop='true']")) 'Send via Notes dynamicMenu must set invalidateContentOnDrop.'
Assert-Check ($notesSource -match 'NotesEmail_ExtractTag') 'Tag-based notes extractor is missing.'
# Free-text fields must be lifted out before the address tags are scanned, or a
# bracketed token inside them is read as a real tag.
Assert-Check ($notesSource -match "(?s)' 1\. \[BODY\].*?' 2\. \[SUBJECT\].*?' 4\. \[TO\]") 'BODY and SUBJECT must be extracted before the address tags.'
Assert-Check ($notesSource -match 'probeBodyOpen') 'Tag-vs-legacy dispatch must ignore the [BODY] region.'
Assert-Check ($notesSource -match 'placeholderType = shp\.PlaceholderFormat\.Type') 'Notes placeholder lookup must read PlaceholderFormat into a variable, not inside the If condition.'
Assert-Check ($notesSource -match '(?m)^\s*Case vbCr, vbLf, " ", vbTab, Chr\(11\)') 'Notes body trimming must strip vbCr, the PowerPoint paragraph separator.'
Assert-Check ($notesSource -match 'SetUpNote') 'SetUpNote label text is missing.'
Assert-Check ($notesSource -match 'SendEmail') 'SendEmail label text is missing.'
Assert-Check ($updateSource -match 'Public Const PL_TOOLS_VERSION As String = "\d+\.\d+\.\d+"') 'Update version must use MAJOR.MINOR.PATCH.'
# The installer's default version must match the add-in, and the installed
# file and Add-ins entry carry it (PLToolsPPTAddin_v1_5_1).
$setupPath = Join-Path (Split-Path -Parent $PSScriptRoot) 'installer\setup.iss'
$setupSource = Get-Content -LiteralPath $setupPath -Raw -Encoding utf8
$addinVersion = [regex]::Match($updateSource, 'PL_TOOLS_VERSION As String = "([^"]+)"').Groups[1].Value
$setupVersion = [regex]::Match($setupSource, '(?m)^#define MyAppVersion "([^"]+)"').Groups[1].Value
Assert-Check ($setupVersion -ceq $addinVersion) "installer/setup.iss MyAppVersion '$setupVersion' differs from PL_TOOLS_VERSION '$addinVersion'."
Assert-Check ($setupSource -match '(?m)^#define MyAddinKey "App03_PLToolsPPTAddin_" \+ MyVersionTag\s*$') 'The installed add-in name must start with App03 and carry the version (App03_PLToolsPPTAddin_v<x_y_z>): the Excel installer finds it by that prefix.'
# Upgrades remove every other App03 add-in (registration and file), not just stop it auto-loading.
Assert-Check ($setupSource -notmatch "RegWriteDWordValue\([^)]*'AutoLoad', 0\)") 'setup.iss must remove old App03 registrations, not only turn off their auto-load.'
Assert-Check ($setupSource -match "FindFirst\(Dir \+ '\\App03\*\.ppam'") 'setup.iss must delete the other App03*.ppam files.'
# The installer carries its own icon (assets/icons, made by scripts/make_installer_icon.py).
$iconMatch = [regex]::Match($setupSource, '(?m)^SetupIconFile=(.+?)\s*$')
Assert-Check $iconMatch.Success 'setup.iss must set SetupIconFile.'
if ($iconMatch.Success) {
    $iconPath = Join-Path (Split-Path -Parent $setupPath) $iconMatch.Groups[1].Value
    Assert-Check (Test-Path -LiteralPath $iconPath) "Installer icon not found: $iconPath"
    if (Test-Path -LiteralPath $iconPath) {
        $iconBytes = [IO.File]::ReadAllBytes((Resolve-Path -LiteralPath $iconPath).Path)
        Assert-Check ($iconBytes.Length -gt 6 -and $iconBytes[0] -eq 0 -and $iconBytes[1] -eq 0 -and $iconBytes[2] -eq 1 -and $iconBytes[3] -eq 0 -and $iconBytes[4] -ge 5) 'The installer icon must be an .ico with at least five sizes (16 to 256 px).'
    }
}
Assert-Check ($setupSource -match '(?m)^UninstallDisplayIcon=\{uninstallexe\}\s*$') 'setup.iss must show the icon in the Apps list (UninstallDisplayIcon={uninstallexe}).'
# Signing must run inside ISCC: signing the finished EXE afterwards leaves the
# setup engine copy in %TEMP% unsigned, and Smart App Control blocks it
# (Error 4551, first 1.5.1 installer).
Assert-Check ($setupSource -match '(?m)^SignTool=plsign\s*$' -and $setupSource -match '(?m)^SignedUninstaller=yes\s*$') 'installer/setup.iss must sign through SignTool=plsign with SignedUninstaller=yes.'
# The update channel is this public repository. Through 1.5.5 it pointed at
# PLToolsPPTAddin-Releases, which no longer exists, and the old check only
# asserted that the name was present, so every update check failed unnoticed.
# Pin the exact owner/repository, and make every releases link in the docs and
# the publishing example agree with it.
$expectedUpdateChannel = 'KwangBeomPark/03_vba_PPT_Addin'
$ownerMatch = [regex]::Match($updateSource, '(?m)^Private Const cUPDATE_OWNER As String = "([^"]+)"')
$repositoryMatch = [regex]::Match($updateSource, '(?m)^Private Const cUPDATE_REPOSITORY As String = "([^"]+)"')
$updateChannel = $ownerMatch.Groups[1].Value + '/' + $repositoryMatch.Groups[1].Value
Assert-Check ($ownerMatch.Success -and $repositoryMatch.Success -and $updateChannel -ceq $expectedUpdateChannel) "Update channel must be '$expectedUpdateChannel', found '$updateChannel'."
Assert-Check ($updateSource -notmatch 'PLToolsPPTAddin-Releases') 'Update module still refers to the retired PLToolsPPTAddin-Releases channel.'
# Every URL the module builds must come from those two constants: the only
# GitHub string literals allowed are the bare hosts, and the latest-release API,
# the releases page and the expected asset URL must each append cUPDATE_REPOSITORY.
foreach ($githubLiteral in [regex]::Matches($updateSource, '(?i)"(https?://(?:api\.)?github\.com/[^"]*)"')) {
    Assert-Check ($githubLiteral.Groups[1].Value -cin @('https://api.github.com/repos/', 'https://github.com/')) "Update module hard-codes a GitHub URL '$($githubLiteral.Groups[1].Value)'; build it from cUPDATE_OWNER and cUPDATE_REPOSITORY."
}
Assert-Check ($updateSource -match '"https://api\.github\.com/repos/" & cUPDATE_OWNER & "/" & _\s+cUPDATE_REPOSITORY & "/releases/latest"') 'The latest-release API URL must be built from cUPDATE_OWNER and cUPDATE_REPOSITORY.'
Assert-Check ($updateSource -match 'releasePageUrl = "https://github\.com/" & cUPDATE_OWNER & "/" & _\s+cUPDATE_REPOSITORY & "/releases"') 'The releases page URL must be built from cUPDATE_OWNER and cUPDATE_REPOSITORY.'
Assert-Check ($updateSource -match 'expectedUrl = "https://github\.com/" & cUPDATE_OWNER & "/" & cUPDATE_REPOSITORY & _\s+"/releases/download/v"') 'The expected asset URL must be built from cUPDATE_OWNER and cUPDATE_REPOSITORY.'
$channelDocFiles = @(Get-ChildItem -LiteralPath $repositoryRoot -Filter 'README*.md' -File) + @(Get-ChildItem -LiteralPath (Join-Path $repositoryRoot 'docs') -Filter '*.md' -File)
foreach ($docFile in $channelDocFiles) {
    $docText = Get-Content -LiteralPath $docFile.FullName -Raw -Encoding utf8
    foreach ($link in [regex]::Matches($docText, '(?i)(?<![A-Za-z0-9.-])github\.com/([A-Za-z0-9_.-]+/[A-Za-z0-9_.-]+)/releases(?![A-Za-z0-9_-])')) {
        Assert-Check ($link.Groups[1].Value -ceq $expectedUpdateChannel) "$($docFile.Name) links to releases of '$($link.Groups[1].Value)', not the update channel '$expectedUpdateChannel'."
    }
}
# Relative links, pictures and heading links in the documents must work on GitHub,
# and every README needs its own demo, manual and pictures: through 1.7.1 the
# Polish one showed the English picture and nothing noticed.
function Test-ExactPath([string]$Path) {
    # Windows ignores case in file names, GitHub does not: compare every part with the name on disk.
    try {
        $root = [IO.Path]::GetFullPath($repositoryRoot).TrimEnd('\')
        $full = [IO.Path]::GetFullPath($Path).TrimEnd('\')
        if (-not $full.StartsWith($root + '\', [StringComparison]::OrdinalIgnoreCase)) { return $false }
        while ($full.Length -gt $root.Length) {
            $parent = [IO.Path]::GetDirectoryName($full)
            $names = [string[]]@([IO.Directory]::GetFileSystemEntries($parent) | ForEach-Object { [IO.Path]::GetFileName($_) })
            if (-not ([Collections.Generic.List[string]]$names).Contains([IO.Path]::GetFileName($full))) { return $false }
            $full = $parent
        }
        return $true
    } catch { return $false }
}
# The names GitHub gives the headings: lower case, punctuation and emoji dropped, spaces to hyphens.
function Get-HeadingAnchors([string]$Path) {
    $text = [IO.File]::ReadAllText($Path, [Text.Encoding]::UTF8) -replace '(?ms)^```.*?^```', ''
    return @([regex]::Matches($text, '(?m)^#{1,6}[ \t]+(.+?)[ \t#]*\r?$') | ForEach-Object { ($_.Groups[1].Value.ToLowerInvariant() -replace '[^\p{L}\p{M}\p{N}\p{Pc}\- ]', '') -replace ' ', '-' })
}
$rawAddress = "https://raw.githubusercontent.com/$expectedUpdateChannel/main/"
foreach ($docFile in $channelDocFiles) {
    $docText = [IO.File]::ReadAllText($docFile.FullName, [Text.Encoding]::UTF8) -replace '(?ms)^```.*?^```', ''
    foreach ($link in [regex]::Matches(($docText -replace '`[^`\r\n]+`', ''), '\]\(([^)\s]+)|\b(?:src|href)="([^"]+)"')) {
        $target = $link.Groups[1].Value + $link.Groups[2].Value
        # A click on a github.com address of a PowerPoint file, relative ones included, ends in
        # "Error loading page": GitHub opens it as a page. Only the raw address downloads it.
        $fromRoot = $target.StartsWith($rawAddress, [StringComparison]::Ordinal)
        if ($fromRoot) { $target = $target.Substring($rawAddress.Length) }
        Assert-Check ($fromRoot -or $target -notmatch '\.pptx?(?:[?#]|$)') "PowerPoint link in $($docFile.Name) must start with ${rawAddress}: $target"
        if ($target -match '^[a-z][a-z0-9+.-]+:') { continue }
        $path, $anchor = $target -split '#', 2
        $path = [Uri]::UnescapeDataString(($path -replace '\?.*$', ''))
        $file = $docFile.FullName
        if ($path) {
            $file = Join-Path $(if ($fromRoot) { $repositoryRoot } else { $docFile.DirectoryName }) $path
            $exists = Test-ExactPath $file
            Assert-Check $exists "Broken link in $($docFile.Name): $target"
            if (-not $exists) { continue }
        }
        if ($anchor -and $file -like '*.md') { Assert-Check ([Uri]::UnescapeDataString($anchor) -cin (Get-HeadingAnchors $file)) "Broken heading link in $($docFile.Name): $target" }
    }
}
foreach ($pair in @(@('README.md', 'en'), @('README.ko.md', 'ko'), @('README.pl.md', 'pl'))) {
    $readmeText = [IO.File]::ReadAllText((Join-Path $repositoryRoot $pair[0]), [Text.Encoding]::UTF8)
    foreach ($media in @('src="assets/pltools-demo.{0}.gif"', 'src="docs/manual/PLTools_Manual.{0}.png"', ('href="' + $rawAddress + 'docs/manual/PLTools_Manual.{0}.pptx"'), '](assets/manual.{0}.png)')) {
        Assert-Check $readmeText.Contains(($media -f $pair[1])) "$($pair[0]) must show its own language: $($media -f $pair[1])"
    }
}
# The publishing example sets $repo once to the channel, and every gh command
# in it targets --repo $repo, never another literal repository.
$releaseProcessText = Get-Content -LiteralPath (Join-Path $repositoryRoot 'docs\release-process.md') -Raw -Encoding utf8
$repoAssignments = @([regex]::Matches($releaseProcessText, '(?m)^\s*\$repo\s*=\s*[''"]([^''"]*)[''"]'))
Assert-Check ($repoAssignments.Count -eq 1 -and $repoAssignments[0].Groups[1].Value -ceq $expectedUpdateChannel) "release-process.md must set `$repo once to '$expectedUpdateChannel' (found $($repoAssignments.Count) assignment(s))."
$repoArguments = @([regex]::Matches($releaseProcessText, '--repo[\s=]+(\S+)'))
Assert-Check ($repoArguments.Count -gt 0) 'release-process.md publishing example has no --repo argument.'
foreach ($repoArgument in $repoArguments) {
    Assert-Check ($repoArgument.Groups[1].Value -ceq '$repo') "release-process.md passes --repo $($repoArgument.Groups[1].Value); use --repo `$repo."
}
# A download whose final URL Windows cannot report must fail; through 1.5.5
# an empty URL skipped the allowed-host check.
$downloadCode = Get-ProcedureCode -Source $updateSource -Name 'Update_DownloadAndVerify'
Assert-Check ($downloadCode -match '(?m)^\s*If finalUrl = "" Then\s*\r?\n\s*Err\.Raise') 'Update_DownloadAndVerify must fail when the final download URL is empty.'
Assert-Check ($downloadCode -match '(?m)^\s*If Not Update_IsAllowedFinalDownloadUrl\(finalUrl, downloadUrl\) Then\s*\r?\n\s*Err\.Raise') 'Update_DownloadAndVerify must check every final download URL against the allowed hosts.'
# ...and the URL checked is the one WinHTTP reports after Send, not a copy of the request URL.
$sendPos = $downloadCode.IndexOf('http.Send')
$readFinalPos = $downloadCode.IndexOf('finalUrl = CStr(http.Option(1))')
$emptyCheckPos = $downloadCode.IndexOf('If finalUrl = "" Then')
Assert-Check ($sendPos -ge 0 -and $readFinalPos -gt $sendPos -and $emptyCheckPos -gt $readFinalPos) 'Update_DownloadAndVerify must read finalUrl from http.Option(1) after Send and before checking it.'
# VBA names are case-insensitive, Let is optional and ":" joins statements.
Assert-Check (([regex]::Matches($downloadCode, '(?im)(?:^|:)\s*(?:Let\s+)?finalUrl\s*=')).Count -eq 1) 'finalUrl must be assigned only from http.Option(1).'
# A 200 answer whose tag cannot be used must clear the badge, in both checks.
Assert-Check ((Get-ProcedureCode -Source $updateSource -Name 'Update_PollBackgroundCheck') -match '(?m)^\s*m_sKnownLatestVersion = Update_GetReleaseTagVersion\(') 'The background check must store the parsed tag (even "") so an unusable tag clears the badge.'
$manualCheckCode = Get-ProcedureCode -Source $updateSource -Name 'Update_CheckForLatestRelease'
$recordPos = $manualCheckCode.IndexOf('Call Update_RecordCheckResult(latestVersion)')
$tagErrorPos = $manualCheckCode.IndexOf('vbObjectError + 811')
Assert-Check ($recordPos -ge 0 -and $tagErrorPos -gt $recordPos) 'Check for Updates must record the result before rejecting an unusable tag.'
# A 404 (no published release) must stop the update button naming a version
# that a click would then report as missing; 403/429 must keep it.
Assert-Check ($manualCheckCode -match '(?m)^\s*Case 404\s*\r?\n\s*Call Update_RecordCheckResult\(""\)\s*\r?\n') 'Check for Updates must record "" on a 404 before reporting it.'
$pollCode = Get-ProcedureCode -Source $updateSource -Name 'Update_PollBackgroundCheck'
Assert-Check ($pollCode -match '(?m)^\s*ElseIf CLng\(http\.Status\) = 404 Then\s*\r?\n\s*m_sKnownLatestVersion = ""\s*\r?\n\s*End If') 'The background check must clear the known version on a 404.'
Assert-Check (([regex]::Matches($pollCode, '(?m)^\s*m_sKnownLatestVersion = ""')).Count -eq 1 -and $pollCode -notmatch '(?i)\b(?:403|429)\b') 'The background check must keep the known version on 403/429.'
# Behavior test: run the real release-JSON reader and tag check from
# Mod08_Update.bas under VBScript. Through 1.5.5 the reader searched the whole
# response for the next "size"/"digest" after the asset name, so another
# asset's values could be taken; and "V1.5.7" passed the version check but
# not the asset URL check. JSON is written with ' for " to keep it readable.
if (Test-Path -LiteralPath $cscript) {
    $updateJsonFns = foreach ($fn in 'Update_JsonSkipWhitespace', 'Update_JsonReadString', 'Update_JsonRootObjectStart',
                                     'Update_JsonStringEnd', 'Update_JsonContainerEnd', 'Update_JsonTopLevelValue',
                                     'Update_JsonTopLevelString', 'Update_JsonTopLevelLong', 'Update_FindReleaseAsset',
                                     'Update_NormalizeVersion', 'Update_TryParseVersion', 'Update_TryParseVersionPart',
                                     'Update_NormalizeReleaseTag', 'Update_GetReleaseTagVersion') {
        $m = [regex]::Match($updateSource, '(?ims)^(?:Private\s+|Public\s+)?(Function|Sub)\s+' + $fn + '\b.*?^End\s+\1\b')
        Assert-Check $m.Success "Update procedure $fn was not found."
        $m.Value
    }
    $updateJsonCode = Convert-VbaToVbs ($updateJsonFns -join "`r`n")
    # VBScript has no Like and no On Error GoTo <label>; both uses are simple pre-checks.
    $updateJsonCode = $updateJsonCode.Replace('partText Like "*[!0-9]*"', 'HasNonDigitForTest(partText)')
    $updateJsonCode = $updateJsonCode.Replace('unicodeHex Like "*[!0-9A-Fa-f]*"', 'HasNonHexForTest(unicodeHex)')
    $updateJsonCode = [regex]::Replace($updateJsonCode, '(?m)^\s*On Error GoTo SafeExit\s*$', '    On Error Resume Next')
    $updateJsonCode = [regex]::Replace($updateJsonCode, '(?m)^SafeExit:\s*$', '')
    # VBScript cannot assign Split() to a variable declared as "Dim parts()".
    $updateJsonCode = [regex]::Replace($updateJsonCode, '(?m)^(\s*Dim\s+\w+)\(\)\s*$', '$1')
    $updateJsonVbs = "Option Explicit`r`n" + $updateJsonCode + "`r`n" + @'
Function HasNonDigitForTest(s)
    Dim re: Set re = New RegExp: re.Pattern = "[^0-9]": HasNonDigitForTest = re.Test(s)
End Function
Function HasNonHexForTest(s)
    Dim re: Set re = New RegExp: re.Pattern = "[^0-9A-Fa-f]": HasNonHexForTest = re.Test(s)
End Function
Function J(s)
    J = Replace(s, "'", Chr(34))
End Function
Function AssetCase(label, json)
    Dim url, size, digest
    url = "-": size = -1: digest = "-"
    If Update_FindReleaseAsset(J(json), "PLToolsPPTAddin-v1.5.7.ppam", url, size, digest) Then
        AssetCase = label & "=" & url & "|" & size & "|" & digest & ";"
    Else
        AssetCase = label & "=none;"
    End If
End Function
Dim exe, ppam, out, t
exe = "{'url':'u1','name':'App03_PLToolsPPTAddin_Setup_v1_5_7.exe','uploader':{'login':'x','name':'PLToolsPPTAddin-v1.5.7.ppam'},'size':222,'digest':'sha256:exe','browser_download_url':'https://x/exe'}"
ppam = "{'url':'u2','name':'PLToolsPPTAddin-v1.5.7.ppam','label':null,'size':111,'digest':'sha256:ppam','browser_download_url':'https://x/ppam'}"
out = ""
' GitHub's order, installer first.
out = out & AssetCase("order", "{'tag_name':'v1.5.7','body':'a } ] \' { [ \'name\':\'PLToolsPPTAddin-v1.5.7.ppam\'','assets':[" & exe & "," & ppam & "]}")
' size and digest before name, another asset after it.
out = out & AssetCase("reordered", "{'assets':[{'size':111,'digest':'sha256:ppam','browser_download_url':'https://x/ppam','name':'PLToolsPPTAddin-v1.5.7.ppam'}," & exe & "]}")
' The ppam has no digest: the next asset's digest must not be used.
out = out & AssetCase("nodigest", "{'assets':[{'name':'PLToolsPPTAddin-v1.5.7.ppam','size':111,'browser_download_url':'https://x/ppam'}," & exe & "]}")
' Only the installer, whose uploader (before and after its own name) carries the ppam name.
out = out & AssetCase("nested", "{'assets':[" & exe & "]}")
out = out & AssetCase("nestedfirst", "{'assets':[{'uploader':{'name':'PLToolsPPTAddin-v1.5.7.ppam'},'name':'App03_PLToolsPPTAddin_Setup_v1_5_7.exe','size':222,'digest':'sha256:exe','browser_download_url':'https://x/exe'}]}")
' Ten digits, one past the largest Long.
out = out & AssetCase("bigsize", "{'assets':[{'name':'PLToolsPPTAddin-v1.5.7.ppam','size':2147483648,'digest':'sha256:ppam','browser_download_url':'https://x/ppam'}]}")
out = out & AssetCase("maxsize", "{'assets':[{'name':'PLToolsPPTAddin-v1.5.7.ppam','size':2147483647,'digest':'sha256:ppam','browser_download_url':'https://x/ppam'}]}")
out = out & AssetCase("notarray", "{'assets':{'name':'PLToolsPPTAddin-v1.5.7.ppam'}}")
' size must be a whole JSON integer.
For Each t In Array("111.5", "111e2", "0111", "-1", "'111'", "0", "111 true", "111 ")
    out = out & AssetCase("size[" & t & "]", "{'assets':[{'name':'PLToolsPPTAddin-v1.5.7.ppam','size':" & t & ",'digest':'sha256:ppam','browser_download_url':'https://x/ppam'}]}")
Next
' Keys are compared after decoding escapes.
out = out & AssetCase("escapedkey", "{'assets':[{'n" & Chr(92) & "u0061me':'PLToolsPPTAddin-v1.5.7.ppam','size':111,'digest':'sha256:ppam','browser_download_url':'https://x/ppam'}]}")
' Malformed or truncated JSON is not read.
out = out & AssetCase("truncated", "{'assets':[" & ppam)
out = out & AssetCase("wrongclose", "{'assets':[" & ppam & "}}")
For Each t In Array("v1.5.7", "V1.5.7", "1.5.7", "v01.5.7", " v1.5.7", "v1.5.7 ", "v1.5", "v1.5.7-beta", "v1.5.7.1", "v10.20.30")
    out = out & "tag[" & t & "]=" & Update_GetReleaseTagVersion(J("{'tag_name':'" & t & "'}")) & ";"
Next
' Only a top-level tag_name counts.
out = out & "nestedtag=" & Update_GetReleaseTagVersion(J("{'author':{'tag_name':'v9.9.9'},'body':'\'tag_name\':\'v8.8.8\''}")) & ";"
out = out & "toptag=" & Update_GetReleaseTagVersion(J("{'author':{'tag_name':'v9.9.9'},'tag_name':'v1.5.7'}")) & ";"
out = out & "notjson=" & Update_GetReleaseTagVersion("<html>") & ";"
out = out & "escapedtag=" & Update_GetReleaseTagVersion(J("{'" & Chr(92) & "u0074ag_name':'v1.5.7'}")) & ";"
out = out & "wrongbracket=" & Update_GetReleaseTagVersion(J("{'tag_name':'v1.5.7']")) & ";"
out = out & "valueaskey=" & Update_GetReleaseTagVersion(J("{'body':'tag_name':'v1.5.7'}")) & ";"
out = out & "truncatedtag=" & Update_GetReleaseTagVersion(J("{'tag_name':'v1.5.7'")) & ";"
' A member without a value, or an empty member, ends the read.
out = out & "missingvalue=" & Update_GetReleaseTagVersion(J("{'body':,'tag_name':'v1.5.7'}")) & ";"
out = out & "leadingcomma=" & Update_GetReleaseTagVersion(J("{,'tag_name':'v1.5.7'}")) & ";"
out = out & "doublecomma=" & Update_GetReleaseTagVersion(J("{'id':1,,'tag_name':'v1.5.7'}")) & ";"
' Literal, number, object and array values before the tag are fine.
out = out & "literals=" & Update_GetReleaseTagVersion(J("{ 'draft' : false , 'n':null,'x':-1.5e3,'o':{},'a':[],'tag_name' : 'v1.5.7' }")) & ";"
WScript.Echo out
'@
    $updateJsonDir = Join-Path ([IO.Path]::GetTempPath()) ('pltools-updatejson-' + [guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $updateJsonDir | Out-Null
    try {
        $updateJsonPath = Join-Path $updateJsonDir 'updatejson.vbs'
        [IO.File]::WriteAllText($updateJsonPath, $updateJsonVbs, [Text.Encoding]::ASCII)
        $savedPreference = $ErrorActionPreference
        $ErrorActionPreference = 'Continue'
        $updateJsonOut = (& $cscript //nologo $updateJsonPath 2>&1 | ForEach-Object { "$_" }) -join ' '
        $ErrorActionPreference = $savedPreference
        $expectedUpdateJson = 'order=https://x/ppam|111|sha256:ppam;reordered=https://x/ppam|111|sha256:ppam;nodigest=none;nested=none;nestedfirst=none;bigsize=none;maxsize=https://x/ppam|2147483647|sha256:ppam;notarray=none;' +
                              "size[111.5]=none;size[111e2]=none;size[0111]=none;size[-1]=none;size['111']=none;size[0]=https://x/ppam|0|sha256:ppam;size[111 true]=none;size[111 ]=https://x/ppam|111|sha256:ppam;" +
                              'escapedkey=https://x/ppam|111|sha256:ppam;truncated=none;wrongclose=none;' +
                              'tag[v1.5.7]=1.5.7;tag[V1.5.7]=;tag[1.5.7]=;tag[v01.5.7]=;tag[ v1.5.7]=;tag[v1.5.7 ]=;tag[v1.5]=;tag[v1.5.7-beta]=;tag[v1.5.7.1]=;tag[v10.20.30]=10.20.30;' +
                              'nestedtag=;toptag=1.5.7;notjson=;escapedtag=1.5.7;wrongbracket=;valueaskey=;truncatedtag=;missingvalue=;leadingcomma=;doublecomma=;literals=1.5.7;'
        Assert-Check ($updateJsonOut.Trim() -ceq $expectedUpdateJson) "Update release JSON test: got '$($updateJsonOut.Trim())'."
    }
    finally {
        Remove-Item -LiteralPath $updateJsonDir -Recurse -Force -ErrorAction SilentlyContinue
    }
}
Assert-Check ($updateSource -match 'Update_CompareVersions') 'Semantic version comparison is missing.'
Assert-Check ($updateSource -match 'Update_FileSha256') 'Downloaded updates must be SHA-256 verified.'
Assert-Check ($updateSource -match 'cCALG_SHA_256 As Long = &H800C&') 'SHA-256 algorithm ID must be a positive Long value.'
Assert-Check ($updateSource -match 'The current add-in will not be replaced or executed automatically') 'Update flow must remain download-only.'
Assert-Check ($updateSource -notmatch '(?i)(ghp_|github_pat_|Authorization\s*[:=])') 'Update module must not contain a GitHub token or Authorization header.'
Assert-Check ($updateSource -match 'http\.Open "GET", Update_LatestReleaseApiUrl\(\), True') 'The background update check must use an asynchronous request.'
Assert-Check ($updateSource -match 'WaitForResponse\(0\)') 'The background update check must poll without blocking.'
Assert-Check ($updateSource -notmatch '(?i)\bSaveSetting\b') 'Update check state is run-time data and must not be written to the registry.'
foreach ($routine in @('Update_StartBackgroundCheck', 'Update_PollBackgroundCheck')) {
    $body = Get-ProcedureBody -Source $updateSource -Name $routine
    Assert-Check ($null -ne $body -and $body -notmatch 'Update_DownloadAndVerify|PL_MsgBox') "$routine must stay silent and must never download."
}
Assert-Check ((Get-ProcedureBody -Source $ribbonStateSource -Name 'EnsureInitialized') -match 'Update_PollBackgroundCheck') 'EnsureInitialized must poll the background update check.'
# The update button is on the PL Tools tab all the time, and on the Home tab only
# while a newer version is known (its group's getVisible).
foreach ($place in @(@("//*[local-name()='tab'][@id='tabPLTools']//*[@id='btnTabCheckForUpdates']", 'PL Tools-tab'), @("//*[local-name()='tab'][@idMso='TabHome']/*[@id='grpHomeUpdate']/*[@id='btnHomeCheckForUpdates']", 'Home-tab'))) {
    $updateNode = $ribbonXml.SelectSingleNode($place[0])
    Assert-Check ($null -ne $updateNode) "The $($place[1]) update button is missing."
    if (-not $updateNode) { continue }
    Assert-Check ($updateNode.GetAttribute('onAction') -eq 'OnAction_CheckForUpdates') "The $($place[1]) update button must run the full update check."
    Assert-Check ($updateNode.GetAttribute('getLabel') -eq 'GetLabel_HomeUpdate') "The $($place[1]) update button must use GetLabel_HomeUpdate."
    Assert-Check ($updateNode.GetAttribute('getImage') -eq 'GetImage_HomeUpdate' -and -not $updateNode.HasAttribute('imageMso') -and -not $updateNode.HasAttribute('image')) "The $($place[1]) update button's icon must come from GetImage_HomeUpdate alone."
    Assert-Check (-not $updateNode.HasAttribute('getVisible') -and -not $updateNode.HasAttribute('visible')) "The $($place[1]) update button must not hide itself."
}
Assert-Check ($null -ne $ribbonXml.SelectSingleNode("//*[@id='grpHomeUpdate'][@getVisible='GetVisible_HomeUpdate']") -and $null -eq $ribbonXml.SelectSingleNode("//*[@id='grpUpdate' or @id='tabPLTools'][@getVisible or @visible]")) 'Only the Home-tab group may hide (GetVisible_HomeUpdate); the PL Tools tab and its Update group always show.'
Assert-Check ((Get-ProcedureCode -Source $ribbonStateSource -Name 'GetVisible_HomeUpdate') -match 'returnedVal = Update_IsNewerVersionKnown\(\)') 'The Home-tab group must show exactly while a newer version is known.'
Assert-Check ($null -eq $ribbonXml.SelectSingleNode("//*[@id='btnUpdateAvailable']") -and $ribbonStateSource -notmatch 'btnUpdateAvailable|GetVisible_UpdateBadge|GetLabel_UpdateBadge') 'The old hide-until-newer update badge is still referenced.'
$homeLabelBody = Get-ProcedureCode -Source $ribbonStateSource -Name 'RibbonState_HomeUpdateLabel'
Assert-Check ((Get-ProcedureCode -Source $ribbonStateSource -Name 'GetLabel_HomeUpdate') -match 'returnedVal = RibbonState_HomeUpdateLabel\(\)') 'GetLabel_HomeUpdate must return RibbonState_HomeUpdateLabel.'
Assert-Check ($null -ne $homeLabelBody -and $homeLabelBody -match 'If Update_IsNewerVersionKnown\(\) Then\s+RibbonState_HomeUpdateLabel = "New v" & Update_GetKnownLatestVersion\(\)\s+Else\s+RibbonState_HomeUpdateLabel = "Check Updates"') 'The Home-tab update button must read New vX.Y.Z only while a newer version is known, else Check Updates.'
Assert-Check ((Get-ProcedureCode -Source $ribbonStateSource -Name 'GetImage_HomeUpdate') -match 'returnedVal = RibbonState_HomeUpdateImage\(\)') 'GetImage_HomeUpdate must return RibbonState_HomeUpdateImage.'
Assert-Check ((Get-ProcedureCode -Source $ribbonStateSource -Name 'RibbonState_HomeUpdateImage') -match 'If Update_IsNewerVersionKnown\(\) Then\s+RibbonState_HomeUpdateImage = "HighImportance"\s+Else\s+RibbonState_HomeUpdateImage = "Info"') 'The Home-tab update button must show the red HighImportance icon only while a newer version is known, else Info.'
# The background answer must reach the button without a PL Tools ribbon click.
$appEventsPath = Join-Path $vbaRoot 'Cls_AppEvents.cls'
Assert-Check (Test-Path -LiteralPath $appEventsPath) 'Cls_AppEvents.cls (PowerPoint events that pick up the update check) is missing.'
if (Test-Path -LiteralPath $appEventsPath) {
    $appEventsSource = Get-Content -LiteralPath $appEventsPath -Raw -Encoding utf8
    Assert-Check ($appEventsSource -match '(?m)^VERSION 1\.0 CLASS\s*$' -and $appEventsSource -match '(?m)^Public WithEvents App As Application\s*$') 'Cls_AppEvents must be a class module with Public WithEvents App As Application.'
    # The whole declaration: PowerPoint ties a handler to its event by name and
    # arguments, and a wrong one does not compile.
    $handlers = [ordered]@{
        'App_WindowSelectionChange' = '\(ByVal Sel As Selection\)'
        'App_WindowActivate'        = '\(ByVal Pres As Presentation, ByVal Wn As DocumentWindow\)'
        'App_AfterPresentationOpen' = '\(ByVal Pres As Presentation\)'
        'App_AfterNewPresentation'  = '\(ByVal Pres As Presentation\)'
    }
    foreach ($handler in $handlers.Keys) {
        Assert-Check ($appEventsSource -match ('(?m)^Private Sub ' + $handler + $handlers[$handler] + '\s*$')) "$handler must be declared Private Sub $handler with PowerPoint's own arguments."
        # Its whole body is the one call (no Exit Sub or condition before it).
        $statements = @((Get-ProcedureCode -Source $appEventsSource -Name $handler) -split "`r?`n" | Select-Object -Skip 1 | ForEach-Object { $_.Trim() } | Where-Object { $_ -ne '' })
        Assert-Check ($statements.Count -eq 1 -and $statements[0] -eq 'PollUpdateCheck') "$handler must do nothing but poll the background update check."
    }
    $pollBody = Get-ProcedureCode -Source $appEventsSource -Name 'PollUpdateCheck'
    Assert-Check ($pollBody -match 'On Error Resume Next\s+Call Update_PollBackgroundCheck') 'An event handler must never raise: PollUpdateCheck needs On Error Resume Next before the poll.'
}
$onLoadCode = Get-ProcedureCode -Source $ribbonStateSource -Name 'Ribbon_onLoad'
Assert-Check ($onLoadCode -match 'Call Update_StartBackgroundCheck\s+Call RibbonState_HookAppEvents') 'Ribbon_onLoad must hook the PowerPoint events right after starting the background check.'
Assert-Check ((Get-ProcedureCode -Source $ribbonStateSource -Name 'RibbonState_HookAppEvents') -match 'Set m_appEvents = New Cls_AppEvents\s+Set m_appEvents\.App = Application') 'RibbonState_HookAppEvents must attach Cls_AppEvents to the PowerPoint application.'
foreach ($updateControl in 'grpHomeUpdate', 'btnHomeCheckForUpdates', 'btnTabCheckForUpdates') {
    Assert-Check ((Get-ProcedureBody -Source $ribbonStateSource -Name 'RibbonState_InvalidateUpdateBadge') -match ('InvalidateControl "' + $updateControl + '"')) "A finished update check must refresh $updateControl."
}
Assert-Check ($null -ne $ribbonXml.SelectSingleNode("//*[local-name()='toggleButton'][@id='tglAutoUpdateCheck']")) 'Users must be able to turn the daily update check off.'

# Settings live in PL_Suite only. The old PLToolsPPTAddin\Settings location is
# touched by nothing but the one-time migration, and the add-in no longer
# searches drives for a company setup .bat or checks a registry schema version.
$migrationProcs = @('Settings_MigrateLegacyRegistry', 'Settings_MigrateLegacyRegistryFrom', 'Settings_ImportCommonOnce', 'Settings_ImportCommonFrom')
$settingsWithoutMigration = Remove-VbaComments $settingsSource
foreach ($proc in $migrationProcs) {
    $settingsWithoutMigration = [regex]::Replace($settingsWithoutMigration, '(?ims)^\s*Public\s+(?:Sub|Function)\s+' + $proc + '\b.*?^\s*End\s+(?:Sub|Function)\b', '')
}
Assert-Check (($settingsWithoutMigration -split "`r?`n" | Where-Object { $_ -match 'cAPP_NAME_LEGACY|cSECTION_LEGACY' -and $_ -notmatch '^\s*Private\s+Const\s' }).Count -eq 0) 'Only the one-time migration may use the old PLToolsPPTAddin\Settings location.'
foreach ($file in $vbaFiles) {
    $code = Remove-VbaComments (Get-Content -LiteralPath $file.FullName -Raw -Encoding utf8)
    Assert-Check ($code -notmatch '"PLToolsPPTAddin"\s*,') "$($file.Name) must not read or write the old PLToolsPPTAddin registry app name directly."
    Assert-Check ($code -notmatch '(?i)Settings_FindLatestSetupBat|Settings_CheckRegistryUpdate|ScanFolderForLatestBat|SchemaVersion|Shell\.Application') "$($file.Name) still contains the removed company setup .bat search or schema check."
}
Assert-Check ($null -eq $ribbonXml.SelectSingleNode("//*[@id='btnCheckRegistry']")) 'The removed Sync Company Settings button is still in the ribbon.'
$autoConfigCode = Get-ProcedureCode -Source (Get-Content -LiteralPath (Join-Path $vbaRoot 'Mod06_AutoConfig.bas') -Raw -Encoding utf8) -Name 'AutoConfig_InitializeDefaults'
$migratePos = if ($autoConfigCode) { $autoConfigCode.IndexOf('If Not Settings_MigrateLegacyRegistry() Then Exit Sub') } else { -1 }
$firstDefaultPos = if ($autoConfigCode) { $autoConfigCode.IndexOf('Settings_Save') } else { -1 }
Assert-Check ($migratePos -ge 0 -and $firstDefaultPos -gt $migratePos) 'AutoConfig_InitializeDefaults must migrate old values first and write no default when the migration failed.'
Assert-Check ($autoConfigCode -notmatch 'PLToolsPPTAddin') 'AutoConfig_InitializeDefaults must check PL_Suite only.'
# Every registry call outside the migration names the PL_Suite app constant,
# so an alias for the old location cannot slip in.
foreach ($file in $vbaFiles) {
    $code = Remove-VbaComments (Get-Content -LiteralPath $file.FullName -Raw -Encoding utf8)
    if ($file.Name -eq 'Mod05_Settings.bas') { $code = $settingsWithoutMigration }
    # VBA identifiers are case-insensitive, so match the call names that way too.
    foreach ($call in [regex]::Matches($code, '(?i)\b(GetSetting|SaveSetting|DeleteSetting|GetAllSettings)\b\s*\(?\s*([^,\s\)]+)')) {
        Assert-Check ($call.Groups[2].Value -eq 'cAPP_SUITE') "$($file.Name): $($call.Groups[1].Value) uses '$($call.Groups[2].Value)' instead of cAPP_SUITE."
    }
}
# Each PL_Suite value a getter reads must have a migration entry for the same
# key and section. Exceptions: the company-only SecurityStampDefault (an
# installer writes it; the old location never had had it) and values newer than the old location
# (StampColor 1.5.2, badge 1.6.0, table lines 1.7.0).
$migrationCode = Remove-VbaComments ([regex]::Match($settingsSource, '(?ims)^Public\s+Function\s+Settings_MigrateLegacyRegistryFrom\b.*?^End\s+Function\b').Value)
$mapPairs = @{}
foreach ($m in [regex]::Matches($migrationCode, 'Array\((cKEY_\w+),\s*(cSEC_\w+),\s*(cKEY_\w+),')) {
    Assert-Check ($m.Groups[1].Value -ceq $m.Groups[3].Value) "Migration entry $($m.Groups[1].Value) must keep the same key name."
    $mapPairs["$($m.Groups[2].Value)|$($m.Groups[3].Value)"] = $true
}
Assert-Check ($mapPairs.Count -ge 14) "The migration table lists $($mapPairs.Count) keys; expected at least 14."
# Mod05 must name keys through cKEY_ constants, or the table check below cannot see them.
Assert-Check ($settingsWithoutMigration -notmatch '(?i)\b(?:GetSetting|SaveSetting)\b\s*\(?\s*cAPP_SUITE\s*,\s*[^,]+,\s*"') 'Mod05_Settings must use cKEY_ constants, not string literals, for registry keys.'
foreach ($m in [regex]::Matches($settingsWithoutMigration, '(?i)GetSetting\s*\(\s*cAPP_SUITE,\s*(cSEC_\w+),\s*(cKEY_\w+)')) {
    $pair = "$($m.Groups[1].Value)|$($m.Groups[2].Value)"
    if ($pair -notin @('cSEC_APP_PPT|cKEY_SECURITY_STAMP_DEFAULT', 'cSEC_APP_PPT|cKEY_STAMP_COLOR',
                       'cSEC_APP_PPT|cKEY_BADGE_FILL_COLOR', 'cSEC_APP_PPT|cKEY_BADGE_SIZE',
                       'cSEC_APP_PPT|cKEY_BADGE_STYLE', 'cSEC_APP_PPT|cKEY_TABLE_LINE_COLOR',
                       'cSEC_APP_PPT|cKEY_TABLE_LINE_WEIGHT')) {
        Assert-Check ($mapPairs.ContainsKey($pair)) "Getter value $pair has no migration entry, so an old value for it would be lost."
    }
}

# Behavior test for the migration: run the real Settings_MigrateLegacyRegistryFrom
# and Mod05 constants under VBScript against an in-memory fake registry.
# VBScript has no On Error GoTo, so the error path (keep the old key) is not
# covered here; run_full_addin_live_test.py exercises the real registry.
if (Test-Path -LiteralPath $cscript) {
    $migrationProc = [regex]::Match($settingsSource, '(?ims)^Public\s+Function\s+Settings_MigrateLegacyRegistryFrom\b.*?^End\s+Function\b').Value
    Assert-Check ($migrationProc -ne '') 'Settings_MigrateLegacyRegistryFrom was not found.'
    $settingsConsts = ([regex]::Matches($settingsSource, '(?m)^(?:Public|Private)\s+Const\s+(\w+)\s+As\s+String\s*=\s*("[^"]*")') | ForEach-Object { "Const $($_.Groups[1].Value) = $($_.Groups[2].Value)" }) -join "`r`n"
    $importProc = [regex]::Match($settingsSource, '(?ims)^Public\s+Function\s+Settings_ImportCommonFrom\b.*?^End\s+Function\b').Value
    Assert-Check ($importProc -ne '') 'Settings_ImportCommonFrom was not found.'
    $migrationVbs = Convert-VbaToVbs ($migrationProc + "`r`n" + $importProc)
    $migrationVbs = [regex]::Replace($migrationVbs, '(?im)^\s*On\s+Error\s+GoTo\s+\w+\s*$', '')
    $migrationVbs = [regex]::Replace($migrationVbs, '(?m)^\s*\w+:\s*$', '')
    $migVbs = "Option Explicit`r`n$settingsConsts`r`nDim gReg`r`n" + $migrationVbs + "`r`n" + @'
Function RegKey(app, sec, key)
    RegKey = LCase(app & "\" & sec & "\" & key)
End Function
Function GetSetting(app, sec, key, def)
    If gReg.Exists(RegKey(app, sec, key)) Then GetSetting = gReg(RegKey(app, sec, key)) Else GetSetting = def
End Function
Sub SaveSetting(app, sec, key, val)
    gReg(RegKey(app, sec, key)) = val
End Sub
Sub DeleteSetting(app, sec)
    Dim k
    For Each k In gReg.Keys
        If Left(k, Len(app & "\" & sec) + 1) = LCase(app & "\" & sec & "\") Then gReg.Remove k
    Next
End Sub
Function GetAllSettings(app, sec)
    Dim k, n
    n = 0
    For Each k In gReg.Keys
        If Left(k, Len(app & "\" & sec) + 1) = LCase(app & "\" & sec & "\") Then n = n + 1
    Next
    If n = 0 Then GetAllSettings = Empty Else GetAllSettings = Array(n)
End Function
Function Dump()
    Dim keys, i, j, t, out
    keys = gReg.Keys
    For i = 0 To UBound(keys) - 1
        For j = i + 1 To UBound(keys)
            If keys(j) < keys(i) Then t = keys(i): keys(i) = keys(j): keys(j) = t
        Next
    Next
    out = ""
    For i = 0 To UBound(keys)
        If out <> "" Then out = out & ";"
        out = out & keys(i) & "=" & gReg(keys(i))
    Next
    Dump = out
End Function
Sub Seed(spec)
    Dim parts, i, kv
    Set gReg = CreateObject("Scripting.Dictionary")
    If spec = "" Then Exit Sub
    parts = Split(spec, ";")
    For i = 0 To UBound(parts)
        kv = Split(parts(i), "=")
        gReg(LCase(kv(0))) = kv(1)
    Next
End Sub
Dim fso, inF, outF, ln0, ret
Set fso = CreateObject("Scripting.FileSystemObject")
Set inF = fso.OpenTextFile(WScript.Arguments(0), 1, False, -1)
Set outF = fso.CreateTextFile(WScript.Arguments(1), True, True)
Do While Not inF.AtEndOfStream
    ln0 = inF.ReadLine
    If Left(ln0, 7) = "IMPORT|" Then
        Seed Mid(ln0, 8)
        ret = Settings_ImportCommonFrom("suite")
    Else
        Seed ln0
        ret = Settings_MigrateLegacyRegistryFrom("old", "settings", "suite")
    End If
    outF.WriteLine Dump() & " ok=" & ret
Loop
outF.Close
'@
    # Seed registry -> expected registry afterwards (keys lower-case, sorted).
    # Lines starting IMPORT| run Settings_ImportCommonFrom instead of the old-location migration.
    $migrationCases = @(
        @('suite\app_ppt\koreanfont=K',
          'suite\app_ppt\koreanfont=K'),
        @('old\settings\koreanfont=OldK;old\settings\smtpserver=old.invalid;suite\app_ppt\smtpserver=new.invalid',
          'suite\app_ppt\koreanfont=OldK;suite\app_ppt\smtpserver=new.invalid'),
        @('old\settings\securitystamptext=OldStamp;suite\app_ppt\securitystampdefault=Company',
          'suite\app_ppt\securitystampdefault=Company'),
        @('old\settings\securitystamptext=OldStamp',
          'suite\app_ppt\securitystamptext=OldStamp'),
        @('old\settings\securitystamptext=OldStamp;suite\app_ppt\securitystamptext=Mine',
          'suite\app_ppt\securitystamptext=Mine'),
        @('old\settings\dividertop=40;old\settings\skipcoverpagenumber=True;old\settings\additionalrecipients=a@b.invalid',
          'suite\app_ppt\dividertop=40;suite\app_ppt\skipcoverpagenumber=True'),
        @('old\settings\additionalrecipients=',
          ''),
        @('old\settings\smtpport=2525;old\settings\emaildomain=@x.invalid;old\settings\englishfont=E',
          'suite\app_ppt\emaildomain=@x.invalid;suite\app_ppt\englishfont=E;suite\app_ppt\smtpport=2525'),
        # A whitespace-only PL_Suite value read as empty (Trim) before, so the old value wins.
        @('old\settings\koreanfont=OldK;suite\app_ppt\koreanfont=  ',
          'suite\app_ppt\koreanfont=OldK'),
        # A valid SkipFirstSlides=0 still wins over the moved cover-page flag.
        @('old\settings\skipcoverpagenumber=True;suite\app_ppt\skipfirstslides=0',
          'suite\app_ppt\skipcoverpagenumber=True;suite\app_ppt\skipfirstslides=0'),
        # Only the old Settings section is deleted; other sections stay.
        @('old\other\x=1;old\settings\koreanfont=K',
          'old\other\x=1;suite\app_ppt\koreanfont=K'),
        # A key nothing reads is dropped with the old section.
        @('old\settings\exportimagewidth=1280',
          ''),
        # PowerPoint no longer writes or reads Common: the old value goes to App_PPT and Common is untouched.
        @('old\settings\koreanfont=OldK;suite\common\koreanfont=Shared',
          'suite\app_ppt\koreanfont=OldK;suite\common\koreanfont=Shared'),
        # Import: Common values are copied into App_PPT and Common is kept.
        @('IMPORT|suite\common\koreanfont=K;suite\common\smtpserver=S',
          'suite\app_ppt\commonimported=1;suite\app_ppt\koreanfont=K;suite\app_ppt\smtpserver=S;suite\common\koreanfont=K;suite\common\smtpserver=S'),
        # Import: an App_PPT value already there wins.
        @('IMPORT|suite\common\koreanfont=K;suite\app_ppt\koreanfont=Mine',
          'suite\app_ppt\commonimported=1;suite\app_ppt\koreanfont=Mine;suite\common\koreanfont=K'),
        # Import: a whitespace-only App_PPT value counts as empty.
        @('IMPORT|suite\common\koreanfont=K;suite\app_ppt\koreanfont=  ',
          'suite\app_ppt\commonimported=1;suite\app_ppt\koreanfont=K;suite\common\koreanfont=K'),
        # Import: runs only once (the marker is set).
        @('IMPORT|suite\app_ppt\commonimported=1;suite\common\koreanfont=K',
          'suite\app_ppt\commonimported=1;suite\common\koreanfont=K'),
        # Import: only the six PowerPoint keys are copied.
        @('IMPORT|suite\common\securitystampdefault=Co;suite\common\smtpport=2525;suite\common\emaildomain=@x.invalid;suite\common\englishfont=E;suite\common\other=1',
          'suite\app_ppt\commonimported=1;suite\app_ppt\emaildomain=@x.invalid;suite\app_ppt\englishfont=E;suite\app_ppt\securitystampdefault=Co;suite\app_ppt\smtpport=2525;suite\common\emaildomain=@x.invalid;suite\common\englishfont=E;suite\common\other=1;suite\common\securitystampdefault=Co;suite\common\smtpport=2525'),
        # Import: nothing to copy still sets the marker.
        @('IMPORT|',
          'suite\app_ppt\commonimported=1'),
        # All old keys at once: 14 land in App_PPT; ClipboardExportWidth, AdditionalRecipients and ExportImagePath (settings removed) are dropped with the old section.
        @('old\settings\koreanfont=1;old\settings\englishfont=2;old\settings\smtpserver=3;old\settings\smtpport=4;old\settings\emaildomain=5;old\settings\additionalrecipients=6;old\settings\securitystamptext=7;old\settings\skipfirstslides=8;old\settings\skipcoverpagenumber=9;old\settings\dividertop=10;old\settings\dividerweight=11;old\settings\dividercolor=12;old\settings\titlefontsize=13;old\settings\redhighlightcolor=14;old\settings\pagenumberformat=15;old\settings\clipboardexportwidth=16;old\settings\exportimagepath=17',
          'suite\app_ppt\dividercolor=12;suite\app_ppt\dividertop=10;suite\app_ppt\dividerweight=11;suite\app_ppt\emaildomain=5;suite\app_ppt\englishfont=2;suite\app_ppt\koreanfont=1;suite\app_ppt\pagenumberformat=15;suite\app_ppt\redhighlightcolor=14;suite\app_ppt\securitystamptext=7;suite\app_ppt\skipcoverpagenumber=9;suite\app_ppt\skipfirstslides=8;suite\app_ppt\smtpport=4;suite\app_ppt\smtpserver=3;suite\app_ppt\titlefontsize=13')
    )
    $migDir = Join-Path ([IO.Path]::GetTempPath()) ('PLTools_MigTest_' + [guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $migDir | Out-Null
    try {
        $migVbsPath = Join-Path $migDir 'mig.vbs'; $migIn = Join-Path $migDir 'in.txt'; $migOut = Join-Path $migDir 'out.txt'
        [IO.File]::WriteAllText($migVbsPath, $migVbs, [Text.Encoding]::Unicode)
        [IO.File]::WriteAllLines($migIn, [string[]]($migrationCases | ForEach-Object { $_[0] }), [Text.Encoding]::Unicode)
        $savedPreference = $ErrorActionPreference
        $ErrorActionPreference = 'Continue'
        $migErrors = (& $cscript //nologo $migVbsPath $migIn $migOut 2>&1 | ForEach-Object { "$_" }) -join ' '
        $migExit = $LASTEXITCODE
        $ErrorActionPreference = $savedPreference
        if ($migErrors.Trim() -ne '' -or $migExit -ne 0 -or -not (Test-Path -LiteralPath $migOut)) {
            Assert-Check $false "Registry migration behavior test did not run cleanly (cscript exit $migExit): $migErrors"
        }
        else {
            $migActual = [IO.File]::ReadAllLines($migOut, [Text.Encoding]::Unicode)
            for ($i = 0; $i -lt $migrationCases.Count; $i++) {
                $got = if ($i -lt $migActual.Count) { $migActual[$i] } else { '<missing>' }
                $expectedMig = $migrationCases[$i][1] + ' ok=True'
                Assert-Check ($got -ceq $expectedMig) ("Registry migration of '{0}' left '{1}', expected '{2}'." -f $migrationCases[$i][0], $got, $expectedMig)
            }
        }
    }
    finally {
        Remove-Item -LiteralPath $migDir -Recurse -Force -ErrorAction SilentlyContinue
    }
}

# Title Color and Highlight Color live in PL Tools-tab menus; the Developer tab
# hex boxes are gone. Every preset is invalidated after a change, so the check
# marks never go stale, and its id carries a valid #RRGGBB.
Assert-Check ($null -eq $ribbonXml.SelectSingleNode("//*[@id='txtDividerColor']")) 'The removed Line Color box is back on the Developer tab.'
Assert-Check ($null -eq $ribbonXml.SelectSingleNode("//*[@id='txtRedHighlightColor']")) 'The removed Red Color box is back on the Developer tab.'
Assert-Check ($null -ne $ribbonXml.SelectSingleNode("//*[local-name()='menu'][@id='mnuTemplate']/*[local-name()='menu'][@id='mnuTitleSettings']/*[local-name()='menu'][@id='mnuTitleColor']")) 'PL Tools > Add Title must contain the Title Color menu.'
Assert-Check ($null -ne $ribbonXml.SelectSingleNode("//*[local-name()='menu'][@id='mnuTableSettings']/*[local-name()='menu'][@id='mnuHighlightColor']")) 'PL Tools > Table Settings must contain the Highlight Color menu.'
$ribbonStateSource = Get-Content -LiteralPath (Join-Path $vbaRoot 'Mod_RibbonState.bas') -Raw -Encoding utf8
$colorInvalidate = Get-ProcedureCode -Source $ribbonStateSource -Name 'InvalidateColorControls'
foreach ($node in $ribbonXml.SelectNodes("//*[starts-with(@id,'tglTitleColor_') or starts-with(@id,'tglHighlightColor_') or starts-with(@id,'tglStampColor_') or starts-with(@id,'tglBadgeFill_') or starts-with(@id,'tglTableColor_')]")) {
    $id = $node.GetAttribute('id')
    Assert-Check ($id -match '_[0-9A-F]{6}$') "Color preset $id must end in an upper-case RRGGBB code."
}
# Each PL Tools-tab settings menu: its presets and label are refreshed after a change.
$presetMenus = @(
    @{ Menu = 'mnuTitleColor'; Prefix = 'tglTitleColor_'; Proc = 'InvalidateColorControls' },
    @{ Menu = 'mnuHighlightColor'; Prefix = 'tglHighlightColor_'; Proc = 'InvalidateColorControls' },
    @{ Menu = 'mnuStampColor'; Prefix = 'tglStampColor_'; Proc = 'InvalidateColorControls' },
    @{ Menu = 'mnuTableColor'; Prefix = 'tglTableColor_'; Proc = 'InvalidateTableControls' },
    @{ Menu = 'mnuTableWeight'; Prefix = 'tglTableWeight'; Proc = 'InvalidateTableControls' },
    @{ Menu = 'mnuBadgeFill'; Prefix = 'tglBadgeFill_'; Proc = 'InvalidateBadgeControls' },
    @{ Menu = 'mnuBadgeSize'; Prefix = 'tglBadgeSize'; Proc = 'InvalidateBadgeControls' },
    @{ Menu = 'mnuBadgeStyle'; Prefix = 'tglBadgeStyle_'; Proc = 'InvalidateBadgeControls' },
    @{ Menu = 'mnuDividerTop'; Prefix = 'tglDividerTop'; Proc = 'InvalidateDividerControls' },
    @{ Menu = 'mnuDividerWeight'; Prefix = 'tglDividerWeight'; Proc = 'InvalidateDividerControls' },
    @{ Menu = 'mnuPageNumberFormat'; Prefix = 'tglPageFormat'; Proc = 'InvalidatePageNumberFormatControls' },
    @{ Menu = 'mnuTitleSize'; Prefix = 'tglTitleSize'; Proc = 'InvalidateTitleSizeControls' }
)
foreach ($pm in $presetMenus) {
    $procCode = Get-ProcedureCode -Source $ribbonStateSource -Name $pm.Proc
    Assert-Check ($procCode -match ('"' + $pm.Menu + '"')) "$($pm.Proc) does not refresh $($pm.Menu)."
    $presets = $ribbonXml.SelectNodes("//*[local-name()='menu'][@id='$($pm.Menu)']/*[local-name()='toggleButton'][starts-with(@id,'$($pm.Prefix)')]")
    Assert-Check ($presets.Count -ge 3) "$($pm.Menu) has $($presets.Count) presets."
    foreach ($node in $presets) {
        $id = $node.GetAttribute('id')
        Assert-Check ($procCode -match ('"' + [regex]::Escape($id) + '"')) "$($pm.Proc) does not refresh $id."
    }
}
# Divider position/weight and page number format moved to the ribbon menus; the
# Developer tab template group (and Image Export Path) is gone.
Assert-Check ($null -eq $ribbonXml.SelectSingleNode("//*[@id='grpPLToolsTemplateSettings']")) 'The removed Developer tab template settings group is back.'
Assert-Check ($allVbaSource -notmatch '(?i)ExportImagePath|TemplateSettings') 'Image Export Path and the Developer tab template callbacks were removed; nothing may refer to them.'
Assert-Check ($null -ne $ribbonXml.SelectSingleNode("//*[local-name()='menu'][@id='mnuTemplate']/*[local-name()='menu'][@id='mnuTitleSettings']/*[local-name()='menu'][@id='mnuDividerTop']")) 'PL Tools > Add Title must contain the Divider Position menu.'
Assert-Check ($null -ne $ribbonXml.SelectSingleNode("//*[local-name()='menu'][@id='mnuTemplate']/*[local-name()='menu'][@id='mnuTitleSettings']/*[local-name()='menu'][@id='mnuDividerWeight']")) 'PL Tools > Add Title must contain the Divider Weight menu.'
Assert-Check ($null -ne $ribbonXml.SelectSingleNode("//*[local-name()='menu'][@id='mnuPageNumbers']/*[local-name()='menu'][@id='mnuPageNumberFormat']")) 'PL Tools > Page Numbers must contain the page number Format menu.'
Assert-Check ($null -eq $ribbonXml.SelectSingleNode("//*[starts-with(@label,'Red Selected')]")) 'The number highlight buttons are labeled Highlight: (the color is chosen), not Red Selected.'
# Clear Content Below Divider removes layout text placeholders but keeps
# slide number, date, footer and header placeholders.
$clearableCode = Get-ProcedureCode -Source (Get-Content -LiteralPath (Join-Path $vbaRoot 'Mod04_Template.bas') -Raw -Encoding utf8) -Name 'IsClearableShapeBelowY'
foreach ($keptPh in 'ppPlaceholderSlideNumber', 'ppPlaceholderDate', 'ppPlaceholderFooter', 'ppPlaceholderHeader') {
    Assert-Check ($clearableCode -match $keptPh) "IsClearableShapeBelowY must keep $keptPh."
}
# Add Title refreshes an existing title without losing its text.
$addTitleCode = Get-ProcedureCode -Source (Get-Content -LiteralPath (Join-Path $vbaRoot 'Mod04_Template.bas') -Raw -Encoding utf8) -Name 'AddSlideTitleLine'
$keepPos = $addTitleCode.IndexOf('hadTitleBox = TryGetTitleText(sld, existingTitle)')
$deletePos = $addTitleCode.IndexOf('DeleteShapeIfExists sld, cSHAPE_TITLE_TEXT')
Assert-Check ($keepPos -ge 0 -and $deletePos -gt $keepPos) 'AddSlideTitleLine must read the existing title text before deleting the title box.'

# Behavior test: RGB <-> hex conversion used by the color menus and dialog.
if (Test-Path -LiteralPath $cscript) {
    $colorFns = foreach ($fn in 'Settings_NormalizeHexColor', 'Settings_HexToRGB', 'Settings_RGBToHex') {
        $m = [regex]::Match($settingsSource, '(?ims)^Public\s+Function\s+' + $fn + '\b.*?^End\s+Function\b')
        Assert-Check $m.Success "$fn was not found."
        $m.Value
    }
    $colorVbs = "Option Explicit`r`n" + ([regex]::Replace((Convert-VbaToVbs ($colorFns -join "`r`n")), '&H([0-9A-Fa-f]+)&', '&H$1')) + "`r`n" + @'
Dim out, h
out = ""
For Each h In Array("#000000", "#404040", "#002060", "#0070C0", "#DC3232", "#C00000", "#FF0000", "#FFFFFF", "#123456", "#abcdef")
    out = out & h & "=" & Settings_RGBToHex(Settings_HexToRGB(h)) & ";"
Next
out = out & "rgb=" & Settings_RGBToHex(RGB(18, 52, 86)) & ";navy=" & Settings_NormalizeHexColor("navy")
WScript.Echo out
'@
    $colorDir = Join-Path ([IO.Path]::GetTempPath()) ('pltools-color-' + [guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $colorDir | Out-Null
    try {
        $colorPath = Join-Path $colorDir 'color.vbs'
        [IO.File]::WriteAllText($colorPath, $colorVbs, [Text.Encoding]::ASCII)
        $savedPreference = $ErrorActionPreference
        $ErrorActionPreference = 'Continue'
        $colorOut = (& $cscript //nologo $colorPath 2>&1 | ForEach-Object { "$_" }) -join ' '
        $ErrorActionPreference = $savedPreference
        $expectedColor = '#000000=#000000;#404040=#404040;#002060=#002060;#0070C0=#0070C0;#DC3232=#DC3232;#C00000=#C00000;#FF0000=#FF0000;#FFFFFF=#FFFFFF;#123456=#123456;#abcdef=#ABCDEF;rgb=#123456;navy=#002060'
        Assert-Check ($colorOut.Trim() -ceq $expectedColor) "Color conversion test: got '$($colorOut.Trim())'."
    }
    finally {
        Remove-Item -LiteralPath $colorDir -Recurse -Force -ErrorAction SilentlyContinue
    }
}

# PL Tools tab (1.7.0): everything that was on the Home tab, in six groups,
# right after the Home tab. The Home tab keeps only the new-version button.
$plTab = $ribbonXml.SelectSingleNode("//*[local-name()='tab'][@id='tabPLTools']")
Assert-Check ($null -ne $plTab -and $plTab.GetAttribute('label') -ceq 'PL Tools' -and $plTab.GetAttribute('insertAfterMso') -ceq 'TabHome') 'The PL Tools tab must sit right after the Home tab.'
$groupOrder = @($ribbonXml.SelectNodes("//*[local-name()='tab'][@id='tabPLTools']/*") | ForEach-Object { $_.GetAttribute('id') })
Assert-Check (($groupOrder -join ',') -ceq 'grpAdjust,grpTable,grpManual,grpFormat,grpEmail,grpUpdate') "PL Tools groups are $($groupOrder -join ', ')."
$groupItems = @{
    grpTable  = 'btnTableLines,btnRedSelectedMinus,btnRedSelectedUp,mnuTableSettings'
    grpManual = 'btnAddNumberBadge,btnRenumberBadges,btnAddNotesBox,btnAddHighlightBox,mnuBadgeSettings'
    grpFormat = 'splApplyFont,splAddTitle,splPageNumbers'
    grpEmail  = 'boxColEmailMain,boxColShareTools,sepEmailButtons,mnuSendViaNotes'
    grpUpdate = 'btnTabCheckForUpdates'
}
foreach ($groupId in $groupItems.Keys) {
    $items = @($ribbonXml.SelectNodes("//*[local-name()='group'][@id='$groupId']/*") | ForEach-Object { $_.GetAttribute('id') })
    Assert-Check (($items -join ',') -ceq $groupItems[$groupId]) "$groupId holds $($items -join ', ')."
}
$homeItems = @($ribbonXml.SelectNodes("//*[local-name()='tab'][@idMso='TabHome']//*[@id]") | ForEach-Object { $_.GetAttribute('id') })
Assert-Check (($homeItems -join ',') -ceq 'grpHomeUpdate,btnHomeCheckForUpdates') "The Home tab may hold only the new-version button, found $($homeItems -join ', ')."
# Adjust: PowerPoint's own align and distribute commands, icon only, three rows.
$alignRows = @($ribbonXml.SelectNodes("//*[local-name()='group'][@id='grpAdjust']/*[local-name()='box'][*[@idMso]]") | ForEach-Object { @($_.SelectNodes('*') | ForEach-Object { $_.GetAttribute('idMso') }) -join ',' })
Assert-Check (($alignRows -join ';') -ceq 'ObjectsAlignLeftSmart,ObjectsAlignCenterHorizontalSmart,ObjectsAlignRightSmart;ObjectsAlignTopSmart,ObjectsAlignMiddleVerticalSmart,ObjectsAlignBottomSmart;AlignDistributeHorizontally,AlignDistributeVertically') "Adjust align rows are $($alignRows -join ' | ')."
Assert-Check ($ribbonXml.SelectNodes("//*[@idMso][local-name()='control'][not(@showLabel='false')]").Count -eq 0) 'The align and distribute buttons show no label.'
foreach ($pair in 'btnLinesCloser=ChangeLineSpacing(-1)', 'btnLinesWider=ChangeLineSpacing(1)') {
    $buttonId, $call = $pair -split '=', 2
    Assert-Check ($null -ne $ribbonXml.SelectSingleNode("//*[@id='grpAdjust']//*[@id='$buttonId'][@onAction='OnAction_Adjust']")) "Adjust must contain $buttonId with OnAction_Adjust."
    Assert-Check ((Get-ProcedureCode -Source $ribbonStateSource -Name 'OnAction_Adjust') -match ('Case "' + $buttonId + '"\s+Call ' + [regex]::Escape($call))) "$buttonId must run $call."
}
# One click for the usual thing: main button, first menu item with the same
# action, and the VBA routine that runs.
foreach ($split in @(
    @{ Id = 'splMergeText'; Main = 'btnMergeTextMain'; First = 'btnMergeText'; Handler = 'OnAction_Adjust'; Call = 'MergeTextBoxes\(False\)' },
    @{ Id = 'splApplyFont'; Main = 'btnApplyFontMain'; First = 'btnApplyFontCurrentSlide'; Handler = 'OnAction_ApplyFontCurrentSlide'; Call = '' },
    @{ Id = 'splAddTitle'; Main = 'btnAddTitleMain'; First = 'btnAddSlideTitle'; Handler = 'OnAction_Template'; Call = '\w+' },
    @{ Id = 'splPageNumbers'; Main = 'btnPageNumbersMain'; First = 'btnPageNumbersWhole'; Handler = 'OnAction_Template'; Call = '\w+' })) {
    $splitNode = $ribbonXml.SelectSingleNode("//*[local-name()='splitButton'][@id='$($split.Id)']")
    Assert-Check ($null -ne $splitNode -and $null -ne $splitNode.SelectSingleNode("*[1][@id='$($split.Main)'][@onAction='$($split.Handler)']") -and
        $null -ne $splitNode.SelectSingleNode("*[2][local-name()='menu']/*[1][@id='$($split.First)'][@onAction='$($split.Handler)']")) "$($split.Id) must have $($split.Main) as its main button and $($split.First) first in its menu, both with $($split.Handler)."
    if ($split.Call) {
        Assert-Check ((Get-ProcedureCode -Source $ribbonStateSource -Name $split.Handler) -match "Case `"$($split.Main)`", `"$($split.First)`"\s+Call $($split.Call)") "$($split.Handler) must run the same command for $($split.Main) and $($split.First)."
    }
}
foreach ($pair in 'btnMergeTextOneFormat=MergeTextBoxes(True)', 'btnSplitText=SplitTextBoxes') {
    $buttonId, $command = $pair -split '=', 2
    Assert-Check ($null -ne $ribbonXml.SelectSingleNode("//*[@id='grpAdjust']//*[@id='$buttonId'][@onAction='OnAction_Adjust']") -and
        (Get-ProcedureCode -Source $ribbonStateSource -Name 'OnAction_Adjust') -match "Case `"$buttonId`"\s+Call $([regex]::Escape($command))") "Adjust must contain $buttonId, which runs $command."
}
# Line steps: every value is read before the first is written (a run
# that merges with its neighbour half way would be stepped twice), and nothing
# is written when one value is at its smallest.
$adjustSource = Get-Content -LiteralPath (Join-Path $vbaRoot 'Mod09_Adjust.bas') -Raw -Encoding utf8
foreach ($routine in @('ChangeLineSpacing')) {
    $adjustCode = Get-ProcedureCode -Source $adjustSource -Name $routine
    $undoAt = $adjustCode.IndexOf('PL_BeginUndoEntry')
    $firstWrite = [regex]::Match($adjustCode, '\.(?:Font\.Size|SpaceWithin) = ')
    Assert-Check ($undoAt -gt 0 -and $firstWrite.Success -and $firstWrite.Index -gt $undoAt -and $adjustCode.LastIndexOf('steps.Add') -lt $undoAt) "$routine must read every value before it writes the first."
    Assert-Check ($adjustCode -match 'Nothing was changed\."[^\r\n]*\r?\n\s+Exit Sub\s+End If[\s\S]*PL_BeginUndoEntry') "$routine must stop before any change when a value is already at its smallest."
    Assert-Check ($adjustCode -match 'ErrHandler:[\s\S]*PL_FreezeRedraw False') "$routine must redraw the window again after an error."
}
# Table Lines: style and hand-made lines and fills go in one step, the header
# rows and the filled cells are read before that, and white header text does not
# vanish with its fill.
$tableSource = Get-Content -LiteralPath (Join-Path $vbaRoot 'Mod10_Table.bas') -Raw -Encoding utf8
$tableMain = Get-ProcedureCode -Source $tableSource -Name 'FormatTableLines'
Assert-Check ($tableMain.IndexOf('HeaderRowCount(') -gt 0 -and $tableMain.IndexOf('HeaderRowCount(') -lt $tableMain.IndexOf('PL_BeginUndoEntry') -and $tableMain -match 'ErrHandler:[\s\S]*PL_FreezeRedraw False') 'Table Lines must read the header rows before the first change and redraw after an error.'
$tableOne = Get-ProcedureCode -Source $tableSource -Name 'FormatOneTable'
Assert-Check ($tableOne -match '= FontParts\([\s\S]*tbl\.ApplyStyle cSTYLE_NO_GRID, False[\s\S]*RestoreFonts\(' ) 'Table Lines must note the fonts before ApplyStyle (it resets font names and italics) and put them back after it.'
Assert-Check ($tableOne -match 'ReadableParts\([\s\S]*tbl\.ApplyStyle cSTYLE_NO_GRID, False[\s\S]*KeepTextReadable\(' ) 'Table Lines must note the filled cells, clear the style, then keep the text of those cells readable.'
# Merge and Split: everything is checked before the first change, the rest of a
# failed run can be undone, and boxes are deleted only after their text is over.
$textBoxSource = Get-Content -LiteralPath (Join-Path $vbaRoot 'Mod11_TextBoxes.bas') -Raw -Encoding utf8
foreach ($routine in 'MergeTextBoxes', 'SplitTextBoxes') {
    $code = Get-ProcedureCode -Source $textBoxSource -Name $routine
    Assert-Check ($code -match 'SelectedTextBoxes\(problem\)[\s\S]*If problem <> "" Then[\s\S]*Exit Sub[\s\S]*PL_BeginUndoEntry[\s\S]*ErrHandler:[\s\S]*PL_FreezeRedraw False') "$routine must check the selection before the first change and redraw after an error."
}
$mergeCode = Get-ProcedureCode -Source $textBoxSource -Name 'MergeTextBoxes'
Assert-Check ($mergeCode.LastIndexOf('JoinTexts(') -lt $mergeCode.IndexOf('.Delete')) 'Merge Text must add all text before it deletes a box.'
# A shape clicked inside a group: Selection.ShapeRange is the whole group.
foreach ($pickTool in @(@($adjustSource, 'SelectedTextParts'), @($tableSource, 'SelectedTableShapes'), @($fontSource, 'ProcessSelectionForNumberColor'), @($templateSource, 'GetSelectedBadge'))) {
    $pickCode = Get-ProcedureCode -Source $pickTool[0] -Name $pickTool[1]
    Assert-Check ($pickCode -match 'PL_SelectedShapes\(' -and $pickCode -notmatch '\.(?:Child)?ShapeRange\b') "$($pickTool[1]) must take the shapes from PL_SelectedShapes, or it works on the whole group."
}
# Several selected table cells are a ppSelectionShapes selection (measured):
# every tool that goes through the shapes must ask which cells are marked.
foreach ($cellTool in @(@($adjustSource, 'AddShapeText'), @($fontSource, 'ProcessSelectionForNumberColor'))) {
    Assert-Check ((Get-ProcedureCode -Source $cellTool[0] -Name $cellTool[1]) -match 'PL_HasSelectedCells\(shp\.Table\)') "$($cellTool[1]) must change only the selected table cells when some are selected."
}
Assert-Check ($null -ne $ribbonXml.SelectSingleNode("//*[@id='btnAddNumberBadge'][local-name()='button'][not(@idQ)][@onAction='OnAction_AddNumberBadge']")) 'Add Badge needs the local id btnAddNumberBadge (Quick Access Toolbar copies point at it) and its VBA callback.'
Assert-Check ($null -ne $ribbonXml.SelectSingleNode("//*[@id='btnRenumberBadges'][@onAction='OnAction_RenumberBadges']")) 'Renumber Badges must call OnAction_RenumberBadges.'
Assert-Check ($null -ne $ribbonXml.SelectSingleNode("//*[@id='btnAddNotesBox'][@onAction='OnAction_AddNotesBox']")) 'Add Notes Box must call OnAction_AddNotesBox.'
Assert-Check ($null -ne $ribbonXml.SelectSingleNode("//*[@id='btnAddHighlightBox'][@onAction='OnAction_AddHighlightBox']")) 'Add Highlight Box must call OnAction_AddHighlightBox.'
# Badge Settings keeps three choices: color, size, style. Shape (always a
# circle), font color (white or black by the fill) and a typed size are gone.
$badgeMenus = @($ribbonXml.SelectNodes("//*[local-name()='menu'][@id='mnuBadgeSettings']/*") | ForEach-Object { $_.GetAttribute('id') })
Assert-Check (($badgeMenus -join ',') -ceq 'mnuBadgeFill,mnuBadgeSize,mnuBadgeStyle') "Badge Settings holds $($badgeMenus -join ', ')."
foreach ($goneId in 'mnuBadgeText', 'mnuBadgeShape', 'btnBadgeSizeCustom', 'btnBadgeTextCustom', 'sepBadge') {
    Assert-Check ($null -eq $ribbonXml.SelectSingleNode("//*[@id='$goneId']")) "$goneId was removed in 1.6.0 and is back."
}
Assert-Check ($null -eq $ribbonXml.SelectSingleNode("//*[starts-with(@id,'tglBadgeShape_') or starts-with(@id,'tglBadgeText_')]")) 'The badge shape and font color presets were removed in 1.6.0.'
Assert-Check ($allVbaSource -notmatch '\b(?:Settings_(?:Get|Save)Badge(?:Shape|TextColor)|cKEY_BADGE_(?:SHAPE|TEXT_COLOR)|cAUTO_BADGE_(?:SHAPE|TEXT_COLOR)|(?:GetLabel|GetPressed|OnAction)_Badge(?:Shape|Text)|OnAction_BadgeSizeCustom)\b') 'Nothing may read or write the removed badge shape, font color or typed size.'
$badgeInvalidate = Get-ProcedureCode -Source $ribbonStateSource -Name 'InvalidateBadgeControls'
foreach ($node in $ribbonXml.SelectNodes("//*[starts-with(@id,'tglBadge')] | //*[@id='mnuBadgeFill' or @id='mnuBadgeSize' or @id='mnuBadgeStyle']")) {
    $id = $node.GetAttribute('id')
    Assert-Check ($badgeInvalidate -match ('"' + [regex]::Escape($id) + '"')) "InvalidateBadgeControls does not refresh $id."
}
$templateSource = Get-Content -LiteralPath (Join-Path $vbaRoot 'Mod04_Template.bas') -Raw -Encoding utf8
$badgeCode = Get-ProcedureCode -Source $templateSource -Name 'NextBadgeNumber'
Assert-Check ($badgeCode -match 'BadgeNumber\(selectedBadge\)\s*\+\s*1') 'A selected badge with a number n must give n + 1.'
Assert-Check ($ribbonStateSource -match 'Call Badge_RestartSequence') 'Changing the badge style must restart the sequence at 1, A or a.'
$createBadge = Get-ProcedureCode -Source $templateSource -Name 'CreateBadgeShape'
Assert-Check ($createBadge -match 'AddShape\(msoShapeOval' -and $createBadge -notmatch 'msoShapeRoundedRectangle') 'New badges are always circles.'
Assert-Check ($createBadge -match 'Font\.Color\.RGB = BadgeTextColorFor\(fillRgb\)') 'The badge number color must come from BadgeTextColorFor.'

# Notes box: badge copies inside it must not count as slide badges (they would
# change the next badge number); the look is fixed: 0.5 pt black outline, no
# fill, 11 pt description text in the Apply Font fonts. It asks before adding
# rows, and only then starts the undo entry.
$isBadge = Get-ProcedureCode -Source $templateSource -Name 'IsBadgeShape'
$notesGuard = $isBadge.IndexOf('If shp.Tags(cNOTES_TAG) <> "" Then Exit Function')
Assert-Check ($notesGuard -ge 0 -and $notesGuard -lt $isBadge.IndexOf('IsBadgeShape = True')) 'IsBadgeShape must leave out notes-box parts before anything else.'
Assert-Check ($templateSource -match 'Private Const cNOTES_LINE_WEIGHT As Single = 0\.5!' -and $templateSource -match 'Private Const cNOTES_FONT_SIZE As Single = 11!' -and $templateSource -match 'Private Const cNOTES_LEFT_RATIO As Single = 0\.7!') 'Notes box: 0.5 pt outline, 11 pt text, right 30%.'
$notesFrame = Get-ProcedureCode -Source $templateSource -Name 'CreateNotesFrame'
Assert-Check ($notesFrame -match 'Fill\.Visible = msoFalse' -and $notesFrame -match 'Line\.ForeColor\.RGB = RGB\(0, 0, 0\)' -and $notesFrame -match 'FindTitleSeparatorY') 'The notes frame has no fill, a black outline, and starts under a PL Tools divider.'
$notesText = Get-ProcedureCode -Source $templateSource -Name 'CreateNotesText'
foreach ($fontPart in 'NameFarEast = TemplateKoreanFont\(\)', 'NameAscii = TemplateEnglishFont\(\)', 'Size = cNOTES_FONT_SIZE', 'WordWrap = msoTrue', 'ppAutoSizeShapeToFitText') {
    Assert-Check ($notesText -match $fontPart) "CreateNotesText must set $fontPart."
}
$notesMain = Get-ProcedureCode -Source $templateSource -Name 'AddNotesBox'
$askPos = $notesMain.IndexOf('vbYesNoCancel')
$undoPos = $notesMain.IndexOf('PL_BeginUndoEntry')
$firstBuildPos = $notesMain.IndexOf('BuildNotesBox(')
Assert-Check ($askPos -ge 0 -and $undoPos -gt $askPos) 'Add Notes Box must ask about missing rows before it changes anything.'
Assert-Check ($firstBuildPos -gt $undoPos -and $notesMain.IndexOf('.Ungroup') -lt 0) 'Add Notes Box may change slides (BuildNotesBox) only after PL_BeginUndoEntry.'
# No procedure on the notes box path may delete a shape: a row's text was written by someone.
foreach ($notesProc in 'AddNotesBox', 'BuildNotesBox', 'NotesRowLabels', 'CollectNotesParts', 'PairNotesParts', 'PairBeats', 'BadgeBeats', 'PairGap', 'NotesBoxIsWhole', 'UngroupNotesGroups', 'RecordNotesEffects', 'RestoreNotesEffects', 'LayoutNotesRows', 'NotesPartsRange', 'PlaceFrameAtParts', 'NotesBoxTop', 'GroupNotesParts', 'CreateNotesFrame', 'CreateNotesBadge', 'CreateNotesText', 'TopLevelNotesShape') {
    $notesProcCode = Get-ProcedureCode -Source $templateSource -Name $notesProc
    Assert-Check ($notesProcCode -ne '' -and $notesProcCode -notmatch '\.Delete\b') "$notesProc must exist and must not delete shapes."
}
# Pass 1 (the question) and pass 2 (the build) must agree on which rows exist:
# a text box whose badge copy was deleted still counts, and gets the copy back.
Assert-Check ((Get-ProcedureCode -Source $templateSource -Name 'NotesRowLabels') -match 'NotesRowIdLabel' -and (Get-ProcedureCode -Source $templateSource -Name 'BuildNotesBox') -match 'NotesRowIdLabel') 'NotesRowLabels and BuildNotesBox must use the same row rule (NotesRowIdLabel).'
# All text boxes share one column, whatever the badge sizes.
$layoutRows = Get-ProcedureCode -Source $templateSource -Name 'LayoutNotesRows'
Assert-Check ($layoutRows -match 't\.Left = textLeft' -and $layoutRows -match 't\.Width = w' -and $layoutRows -notmatch 't\.Left = leftEdge \+ b\.Width') 'Notes text boxes must share one left edge and width.'
# Add Badge counts badges inside groups, but never notes box parts.
$highestIn = Get-ProcedureCode -Source $templateSource -Name 'HighestBadgeIn'
Assert-Check ($highestIn -match 'If NotesRole\(shp\) <> "" Then Exit Sub' -and $highestIn -match 'GroupItems' -and (Get-ProcedureCode -Source $templateSource -Name 'HighestBadgeNumber') -match 'HighestBadgeIn') 'The next badge number must look inside groups and skip notes boxes.'
# A notes box whose frame was deleted is still the box (no duplicate rows);
# the frame stays on the slide; a copied-in part with a taken row id gets its
# own row; Page No. : Clear never deletes a notes text box.
$findBox = Get-ProcedureCode -Source $templateSource -Name 'FindNotesBox'
Assert-Check ($findBox -match 'Case "badge", "text"\s+partsInside = partsInside \+ 1' -and $findBox -match 'ElseIf parts > 0 Then') 'FindNotesBox must count rows without a frame as an existing box.'
Assert-Check ($layoutRows -match 'SlideWidth' -and $layoutRows -match 'frame\.Left = slideW - frame\.Width') 'LayoutNotesRows must keep a widened frame on the slide.'
# The question and the build pair rows the same way (PairNotesParts): a part
# with a taken row id gets its own row, and which part keeps the id does not
# depend on shape order: the badge and text box beside each other keep the id
# (a description stays with the badge next to it), then badge text, then position.
$pairParts = Get-ProcedureCode -Source $templateSource -Name 'PairNotesParts'
$pairBeats = Get-ProcedureCode -Source $templateSource -Name 'PairBeats'
Assert-Check ((Get-ProcedureCode -Source $templateSource -Name 'NotesRowLabels') -match 'Call PairNotesParts\(CollectNotesParts\(sld\)' -and (Get-ProcedureCode -Source $templateSource -Name 'BuildNotesBox') -match 'Call PairNotesParts\(parts') 'The question and the build must pair notes rows with PairNotesParts.'
Assert-Check ($pairParts -match 'PairBeats\(' -and $pairParts -match 'BadgeBeats\(' -and $pairParts -match 'FreeRowId') 'PairNotesParts must choose the part that keeps a row id by position and content, and give the others free ids.'
$gapTest = $pairBeats.IndexOf('If Abs(g1 - g2) > 0.5 Then')
Assert-Check ($pairBeats -match 'g1 = PairGap\(b1, t1\)' -and $gapTest -ge 0 -and $gapTest -lt $pairBeats.IndexOf('BadgeMatchesRow')) 'PairBeats must put the badge beside the text box before the badge text.'
# Cleanups that delete shapes by what they look like must leave notes box parts alone.
foreach ($predicate in 'IsFooterNumberTextBox', 'IsSecurityStampShape') {
    Assert-Check ((Get-ProcedureCode -Source $templateSource -Name $predicate) -match 'If NotesRole\(shp\) <> "" Then Exit Function') "$predicate must leave notes box parts alone."
}
# Ungrouping drops a group's animation (checked in PowerPoint). A whole box is
# lined up inside its group, so nothing on the group is touched; only a box that
# needs parts added is ungrouped, after the effects of every notes group are
# recorded (one call, before any group is undone, so their order holds), and
# what could not be put back is reported.
$ungroupNotes = Get-ProcedureCode -Source $templateSource -Name 'UngroupNotesGroups'
$buildNotes = Get-ProcedureCode -Source $templateSource -Name 'BuildNotesBox'
$recordPos = $ungroupNotes.IndexOf('Call RecordNotesEffects(sld, found')
Assert-Check ($recordPos -ge 0 -and $recordPos -lt $ungroupNotes.IndexOf('For Each shp In found') -and $recordPos -lt $ungroupNotes.IndexOf('.Ungroup')) 'UngroupNotesGroups must record the effects of all notes groups before it undoes any.'
Assert-Check ($buildNotes -match 'inPlace = NotesBoxIsWhole\(' -and $buildNotes -match 'If Not inPlace Then\s+Set effects = UngroupNotesGroups' -and $buildNotes -match 'If inPlace Then\s+Set BuildNotesBox = grp') 'A whole notes box must be lined up inside its group, without ungrouping it.'
Assert-Check ($buildNotes -match 'notKept = notKept \+ RestoreNotesEffects' -and $notesMain -match 'animSlides') 'Add Notes Box must report animation it set again or could not keep.'
# A new box, and a box whose parts are all loose, is never grouped (1.6.1): only
# a box that was a group is grouped again; the loose parts are selected instead.
$looseExit = $buildNotes.IndexOf('If Not grouped Then' + "`r`n" + '        Set BuildNotesBox = frame')
Assert-Check ($looseExit -ge 0 -and $looseExit -lt $buildNotes.IndexOf('GroupNotesParts(sld)') -and ([regex]::Matches($buildNotes, 'grouped = True')).Count -eq 1 -and $buildNotes -match 'Else\s+grouped = True\s+inPlace = NotesBoxIsWhole\(') 'A new or loose notes box must never be grouped; only a box that was a group is grouped again.'
Assert-Check ($notesMain -match 'NotesPartsRange\(lastBox\.Parent\)\.Select msoTrue') 'A loose notes box must be selected as all its parts.'
# A frame drawn again for rows still on the slide goes where they are (the box
# may have been moved), on both paths; Clear Content Below Divider keeps or
# deletes a loose box as one, by its top, as it does a grouped one.
Assert-Check (([regex]::Matches($buildNotes, 'Set frame = CreateNotesFrame\(sld\)\s+frameColW = PlaceFrameAtParts\(sld, frame\)')).Count -eq 2 -and $buildNotes -match 'frame\.Left = frame\.Left - \(finalColW - frameColW\)\s+frame\.Width = frame\.Width \+ \(finalColW - frameColW\)\s+End If\s+noRoom = Not LayoutNotesRows') 'A frame drawn again for existing rows must be placed at those rows (loose and grouped paths).'
$placeFrame = Get-ProcedureCode -Source $templateSource -Name 'PlaceFrameAtParts'
Assert-Check ($placeFrame -match 'frame\.Left = textLeft - cNOTES_GAP - colW - cNOTES_PAD' -and $placeFrame -match 'frame\.Width = textRight \+ cNOTES_PAD - frame\.Left' -and $placeFrame -match 'If frame\.Top < 0 Then frame\.Top = 0' -and $placeFrame -match 'If room > 0 And frame\.Width > room Then frame\.Width = room') 'A frame drawn again must fit the description column (left and width) and stay on the slide.'
Assert-Check ((Get-ProcedureCode -Source $templateSource -Name 'IsClearableShapeBelowY') -match 'Case "frame", "badge", "text"\s+If NotesBoxTop\(shp\.Parent\) < cutoffY Then Exit Function') 'Clear Content Below Divider must keep or delete a loose notes box as one.'
$restoreFx = Get-ProcedureCode -Source $templateSource -Name 'RestoreNotesEffects'
Assert-Check ($restoreFx -match 'target = rec\(0\) - missingSoFar' -and $restoreFx -match 'If eff\.Index <> target Then eff\.MoveTo target' -and $restoreFx -match 'If Not settled Then RestoreNotesEffects = RestoreNotesEffects \+ 1') 'A restored effect must go to its recorded place (AddEffect may put it last; an effect not restored moves the later ones up), and one that did not settle must be counted.'
Assert-Check ((Get-ProcedureCode -Source $templateSource -Name 'PairGap') -match 'Abs\(badge\.Left \+ badge\.Width \+ cNOTES_GAP - textShp\.Left\)') 'PairGap must measure from the badge place left of the text box, so a badge on top of the text never wins.'
Assert-Check ((Get-ProcedureCode -Source $templateSource -Name 'NotesBoxIsWhole') -match 'If rowBadge\.Count > 0 Or n > 0 Then Exit Function' -and $buildNotes -match 'ElseIf copyPass = 2 And n > 0 Then') 'NotesBoxIsWhole and BuildNotesBox must agree on when a missing badge copy can be made: a copy made inside a box that stays grouped would end up outside the group.'
Assert-Check ($ungroupNotes -match 'altText = altText & vbCrLf & shp\.AlternativeText') 'Every notes group''s alt text must be carried to the new group.'
Assert-Check ($buildNotes -match 'noRoom = Not LayoutNotesRows\(' -and $layoutRows -match 'LayoutNotesRows = \(textLeft \+ w <= slideW' -and $notesMain -match 'If noRoom Then noRoomSlides = JoinListItem\(' -and $notesMain -match 'If noRoomSlides <> "" Then note = JoinLines\(note, "Slide " & noRoomSlides & ": a badge copy in the notes box is too wide') 'Add Notes Box must tell the user when the descriptions have no room on the slide.'
$recordFx = Get-ProcedureCode -Source $templateSource -Name 'RecordNotesEffects'
Assert-Check ($recordFx -match 'Err\.Clear\s+effects\.Add Array\(' -and $recordFx -match 'ms\(i\)\.Exit, dirValue\)\s+(?:''[^
]*\s+)*If Err\.Number <> 0 Then notKept = notKept \+ 1') 'An effect whose settings cannot be read must be counted as not kept, not skipped.'
Assert-Check ($restoreFx -match 'If idxNow <> target Then misplaced = True' -and $restoreFx -match 'trigNow = rec\(2\) And Not misplaced\)') 'Once an effect cannot be put in its place, the later ones must be counted as not kept.'
Assert-Check ($buildNotes -match 'For copyPass = 1 To 2' -and $buildNotes -match 'ElseIf copyPass = 2 And rowBadge\.Count > 0 Then') 'Badge copies from the slide must be made before copies from the box, in the same run.'
Assert-Check ((Get-ProcedureCode -Source $templateSource -Name 'PairGap') -match 'If badge\.Left \+ badge\.Width > textShp\.Left \+ 0\.5 Then PairGap = PairGap \+ cNOTES_OVERLAP_PENALTY') 'A badge reaching into the text box must lose to a badge left of it.'
Assert-Check ($layoutRows -match 'If frame\.Width > slideW Then frame\.Width = slideW') 'The notes frame must never be wider than the slide.'
Assert-Check ($layoutRows -match 'If w < cNOTES_MIN_TEXT_WIDTH Then w = cNOTES_MIN_TEXT_WIDTH') 'Notes text boxes must never get a width below the minimum.'
# The live tests answer the add-in's message boxes but leave PowerPoint's own
# prompts (save changes ...) alone, told apart by title: no add-in message box
# may use PowerPoint's titles.
$ownTitle = [regex]::Match(($allVbaSource -replace ' _\r?\n\s*', ' '), '(?im)MsgBox\b[^\r\n]*,\s*"(Microsoft[^"]*|Save As[^"]*|Open[^"]*)"\s*\)?\s*$')
Assert-Check (-not $ownTitle.Success) "A message box uses a PowerPoint dialog title the live tests leave alone: $($ownTitle.Value)"
$highlight = Get-ProcedureCode -Source $templateSource -Name 'AddHighlightBox'
Assert-Check ($templateSource -match 'Private Const cHIGHLIGHT_WEIGHT As Single = 1\.5!' -and $highlight -match 'Line\.ForeColor\.RGB = Settings_HexToRGB\(Settings_GetBadgeFillColor\(\)\)' -and $highlight -match 'Fill\.Visible = msoFalse') 'Highlight box: 1.5 pt outline in the badge color, no fill.'

# Renumber Badges: all questions come before the first change; only
# DeleteNotesRows deletes, and rows with text only after a Yes.
$renumber = Get-ProcedureCode -Source $templateSource -Name 'RenumberBadges'
$renumberUndo = $renumber.IndexOf('PL_BeginUndoEntry')
Assert-Check ($renumberUndo -gt $renumber.IndexOf('vbYesNoCancel') -and $renumberUndo -gt $renumber.IndexOf('MapBadgeSequence(') -and $renumber.IndexOf('DeleteNotesRows(') -gt $renumberUndo -and $renumber.IndexOf('ApplyBadgeLabels(') -gt $renumberUndo) 'Renumber Badges must ask everything before it changes anything.'
Assert-Check ($renumber -match 'If deleteTextRows Then\s+Call DeleteNotesRows\(textRows\)\s+Else\s+Call MarkRowsKept\(textRows\)' -and ([regex]::Matches($renumber, 'deleteTextRows = True')).Count -eq 1 -and $renumber -match 'Case vbYes\s+deleteTextRows = True') 'Notes rows with text may be deleted only after the user said Yes.'
Assert-Check ($renumber.IndexOf('FindNotesBox(') -gt 0 -and $renumber.IndexOf('FindNotesBox(') -lt $renumber.IndexOf('MapBadgeSequence(')) 'Renumber Badges must refuse a second notes box before it pairs any rows.'
foreach ($renumberProc in 'RenumberBadges', 'FindRowsWithoutBadge', 'MarkRowsKept', 'ApplyBadgeLabels', 'SetBadgeLabel', 'MakeRoomForBadge') {
    Assert-Check ((Get-ProcedureCode -Source $templateSource -Name $renumberProc) -notmatch '\.Delete\b') "$renumberProc must not delete shapes itself."
}
Assert-Check ((Get-ProcedureCode -Source $templateSource -Name 'AddNumberBadge') -match 'FindNotesBox\(sld, notesGroup, notesFrame\) = 2[\s\S]*PL_BeginUndoEntry[\s\S]*MakeRoomForBadge\(sld, number\)[\s\S]*CreateBadgeShape\(') 'Add Badge must make room for an inserted number inside its own undo entry.'

# Behavior test: number color on a badge fill (YIQ rule).
if (Test-Path -LiteralPath $cscript) {
    $textColorFn = [regex]::Match($templateSource, '(?ims)^Private\s+Function\s+BadgeTextColorFor\b.*?^End\s+Function\b').Value
    Assert-Check ($textColorFn -ne '') 'BadgeTextColorFor was not found.'
    # VBScript has no & (Long) suffix: &HFF& -> &HFF, 299& -> 299.
    $textColorVbsFn = [regex]::Replace([regex]::Replace((Convert-VbaToVbs $textColorFn), '&H([0-9A-Fa-f]+)&', '&H$1'), '\b(\d+)&', '$1')
    # Inputs in decimal (VBScript reads &HFFFF as -1): dark red C00000, dark
    # gray, black, white, yellow, gray 128, light red FF6666, gray 127.
    $textColorVbs = "Option Explicit`r`n" + $textColorVbsFn + "`r`n" + @'
Dim out, c
out = ""
For Each c In Array(192, 4210752, 0, 16777215, 65535, 8421504, 6711039, 8355711)
    out = out & Hex(BadgeTextColorFor(c)) & ";"
Next
WScript.Echo out
'@
    $textColorDir = Join-Path ([IO.Path]::GetTempPath()) ('pltools-textcolor-' + [guid]::NewGuid().ToString('N'))
    New-Item -ItemType Directory -Path $textColorDir | Out-Null
    try {
        $textColorPath = Join-Path $textColorDir 'textcolor.vbs'
        [IO.File]::WriteAllText($textColorPath, $textColorVbs, [Text.Encoding]::ASCII)
        $savedPreference = $ErrorActionPreference
        $ErrorActionPreference = 'Continue'
        $textColorOut = (& $cscript //nologo $textColorPath 2>&1 | ForEach-Object { "$_" }) -join ' '
        $ErrorActionPreference = $savedPreference
        # Dark red, dark gray, black -> white; white, yellow, gray 128, light red -> black; gray 127 -> white.
        Assert-Check ($textColorOut.Trim() -ceq 'FFFFFF;FFFFFF;FFFFFF;0;0;0;0;FFFFFF;') "Badge number color test: got '$($textColorOut.Trim())'."
    }
    finally {
        Remove-Item -LiteralPath $textColorDir -Recurse -Force -ErrorAction SilentlyContinue
    }
}

# Add Title menu order: Add Title, Clear Below, Title Settings | Add Stamp,
# Clear Stamp, Stamp Settings. Apply Font has Font Settings. The Developer tab
# keeps only the email settings.
$templateOrder = @($ribbonXml.SelectNodes("//*[local-name()='menu'][@id='mnuTemplate']/*") | ForEach-Object { $_.GetAttribute('id') })
$expectedTemplateOrder = @('btnAddSlideTitle', 'btnClearBelowTitle', 'mnuTitleSettings', 'sepTemplateContentTools', 'btnStampSecurity', 'btnClearSecurityStamp', 'mnuStampSettings')
Assert-Check (($templateOrder -join ',') -ceq ($expectedTemplateOrder -join ',')) "Add Title menu order is $($templateOrder -join ', ')."
Assert-Check ($null -ne $ribbonXml.SelectSingleNode("//*[@id='mnuStampSettings']/*[@id='btnStampText']")) 'Stamp Settings must contain the Stamp Text item.'
Assert-Check ($null -ne $ribbonXml.SelectSingleNode("//*[@id='mnuStampSettings']/*[local-name()='menu'][@id='mnuStampColor']")) 'Stamp Settings must contain the Stamp Color menu.'
Assert-Check ($null -ne $ribbonXml.SelectSingleNode("//*[local-name()='menu'][@id='mnuApplyFont']/*[local-name()='menu'][@id='mnuFontSettings']")) 'Apply Font must contain Font Settings.'
foreach ($fontCtl in 'dmAsianFont', 'dmEnglishFont', 'btnFontsFromSelection') {
    Assert-Check ($null -ne $ribbonXml.SelectSingleNode("//*[@id='mnuFontSettings']/*[@id='$fontCtl']")) "Font Settings must contain $fontCtl."
}
$devBoxes = @($ribbonXml.SelectNodes("//*[local-name()='tab'][@idMso='TabDeveloper']//*[local-name()='editBox']") | ForEach-Object { $_.GetAttribute('id') })
Assert-Check (($devBoxes | Sort-Object) -join ',' -ceq 'txtEmailDomain,txtSMTPPort,txtSMTPServer') "The Developer tab keeps only the email boxes; found $($devBoxes -join ', ')."
# PowerPoint settings live in PL_Suite\App_PPT; only the one-time import reads Common.
Assert-Check ($settingsWithoutMigration -notmatch 'cSEC_COMMON\s*,') 'Only Settings_ImportCommonFrom may read PL_Suite\Common; getters and savers use App_PPT.'
foreach ($file in $vbaFiles) {
    if ($file.Name -eq 'Mod05_Settings.bas') { continue }
    $code = Remove-VbaComments (Get-Content -LiteralPath $file.FullName -Raw -Encoding utf8)
    Assert-Check ($code -notmatch 'cSEC_COMMON') "$($file.Name) must not use PL_Suite\Common."
}
$defaultsCode = Get-ProcedureCode -Source (Get-Content -LiteralPath (Join-Path $vbaRoot 'Mod06_AutoConfig.bas') -Raw -Encoding utf8) -Name 'AutoConfig_InitializeDefaults'
$importPos = $defaultsCode.IndexOf('Settings_ImportCommonOnce()')
$firstSave = $defaultsCode.IndexOf('Settings_Save')
Assert-Check ($importPos -ge 0 -and $firstSave -gt $importPos) 'AutoConfig_InitializeDefaults must copy the Common values before writing any default.'
$legacyPos = $defaultsCode.IndexOf('Settings_MigrateLegacyRegistry()')
Assert-Check ($legacyPos -gt $importPos -and $firstSave -gt $legacyPos) 'AutoConfig_InitializeDefaults order: Common copy, old-location move, then defaults (the add-in used to read PL_Suite before the old location).'

if ($failures.Count -gt 0) {
    # -ErrorAction Continue is required: $ErrorActionPreference is 'Stop', which
    # would make the first Write-Error terminate the script and hide both the
    # remaining failures and the summary below.
    $failures | ForEach-Object { Write-Error $_ -ErrorAction Continue }
    throw "Static checks failed: $($failures.Count) issue(s)."
}

Write-Host "Static checks passed: $($vbaFiles.Count) VBA module(s), $($callbacks.Count) Ribbon callback(s)."
Write-Host "imageMso in use (validity is NOT checked here - confirm each icon renders in PowerPoint):"
$imageMsoValues | Sort-Object -Unique | ForEach-Object { Write-Host "  $_" }
