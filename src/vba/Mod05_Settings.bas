Attribute VB_Name = "Mod05_Settings"
Option Explicit

' ==============================================================================
' HKCU\Software\VB and VBA Program Settings\PL_Suite\App_PPT
' Every PowerPoint setting lives in App_PPT, so PowerPoint can be installed and
' configured on its own: another PL Suite app (the Excel add-in, say) keeps its
' own values even for the same font or SMTP server.
' PL_Suite\Common held values shared with other apps until 1.5.2; it is read
' only once, by Settings_ImportCommonOnce, and never written.
' ==============================================================================
Public Const cAPP_SUITE As String = "PL_Suite"
Public Const cSEC_COMMON As String = "Common"
Public Const cSEC_APP_PPT As String = "App_PPT"

' Old location (HKCU\...\PLToolsPPTAddin\Settings). Nothing reads or writes it
' any more except Settings_MigrateLegacyRegistry, which moves it once.
Private Const cAPP_NAME_LEGACY As String = "PLToolsPPTAddin"
Private Const cSECTION_LEGACY As String = "Settings"

' Setting Keys
Private Const cKEY_KOREAN_FONT As String = "KoreanFont"
Private Const cKEY_ENGLISH_FONT As String = "EnglishFont"
Private Const cKEY_SMTP_SERVER As String = "SMTPServer"
Private Const cKEY_SMTP_PORT As String = "SMTPPort"
Private Const cKEY_EMAIL_DOMAIN As String = "EmailDomain"
Private Const cKEY_SECURITY_STAMP As String = "SecurityStampText"
Private Const cKEY_SECURITY_STAMP_DEFAULT As String = "SecurityStampDefault"
Private Const cKEY_SKIP_FIRST_SLIDES As String = "SkipFirstSlides"
Private Const cKEY_SKIP_COVER_PAGE As String = "SkipCoverPageNumber"
Private Const cKEY_DIVIDER_TOP As String = "DividerTop"
Private Const cKEY_DIVIDER_WEIGHT As String = "DividerWeight"
Private Const cKEY_DIVIDER_COLOR As String = "DividerColor"
Private Const cKEY_TITLE_FONT_SIZE As String = "TitleFontSize"
Private Const cKEY_RED_HIGHLIGHT_COLOR As String = "RedHighlightColor"
Private Const cKEY_PAGE_NUMBER_FORMAT As String = "PageNumberFormat"
Private Const cKEY_STAMP_COLOR As String = "StampColor"
' Badge (Manual > Badge Settings). Since 1.6.0 the badge is always a circle and
' its number white or black by the fill color; old BadgeShape and
' BadgeTextColor values are left in the registry and no longer read.
Private Const cKEY_BADGE_FILL_COLOR As String = "BadgeFillColor"
Private Const cKEY_BADGE_SIZE As String = "BadgeSize"
Private Const cKEY_BADGE_STYLE As String = "BadgeStyle"
Private Const cKEY_TABLE_LINE_COLOR As String = "TableLineColor"
Private Const cKEY_TABLE_LINE_WEIGHT As String = "TableLineWeight"
' Set to "1" once the Common values were copied into App_PPT.
Private Const cKEY_COMMON_IMPORTED As String = "CommonImported"

Public Const cDEFAULT_SECURITY_STAMP As String = "Internal Use Only"

' ==============================================================================
' Settings Getters (PL_Suite -> built-in default)
' ==============================================================================

Public Function Settings_GetKoreanFont() As String
    Dim savedFont As String
    ' 1. PL_Suite\App_PPT
    savedFont = Trim$(GetSetting(cAPP_SUITE, cSEC_APP_PPT, cKEY_KOREAN_FONT, ""))
    ' 2. Built-in default
    If savedFont = "" Then
        savedFont = CStr(cAUTO_KOREAN_FONT)
    End If
    Settings_GetKoreanFont = savedFont
End Function

Public Function Settings_GetEnglishFont() As String
    Dim savedFont As String
    savedFont = Trim$(GetSetting(cAPP_SUITE, cSEC_APP_PPT, cKEY_ENGLISH_FONT, ""))
    If savedFont = "" Then
        savedFont = CStr(cAUTO_ENGLISH_FONT)
    End If
    Settings_GetEnglishFont = savedFont
End Function

Public Function Settings_GetSMTPServer() As String
    Dim savedServer As String
    savedServer = Trim$(GetSetting(cAPP_SUITE, cSEC_APP_PPT, cKEY_SMTP_SERVER, ""))
    If savedServer = "" Then
        savedServer = CStr(cAUTO_SMTP_SERVER)
    End If
    Settings_GetSMTPServer = savedServer
End Function

Public Function Settings_GetSMTPPort() As Long
    Dim savedPort As String
    savedPort = Trim$(GetSetting(cAPP_SUITE, cSEC_APP_PPT, cKEY_SMTP_PORT, ""))

    If Settings_IsValidPortText(savedPort) Then
        Settings_GetSMTPPort = CLng(savedPort)
    Else
        Settings_GetSMTPPort = cAUTO_SMTP_PORT
    End If
End Function

Public Function Settings_GetEmailDomain() As String
    Dim savedDomain As String
    savedDomain = Trim$(GetSetting(cAPP_SUITE, cSEC_APP_PPT, cKEY_EMAIL_DOMAIN, ""))
    If savedDomain = "" Then
        savedDomain = CStr(cAUTO_EMAIL_DOMAIN)
    End If
    Settings_GetEmailDomain = savedDomain
End Function

Public Function Settings_GetSecurityStampText() As String
    Dim savedStamp As String
    ' 1. Check PL_Suite\App_PPT (App-specific override)
    savedStamp = Trim$(GetSetting(cAPP_SUITE, cSEC_APP_PPT, cKEY_SECURITY_STAMP, ""))
    ' 2. Company default stamp text (written by an installer)
    If savedStamp = "" Then
        savedStamp = Trim$(GetSetting(cAPP_SUITE, cSEC_APP_PPT, cKEY_SECURITY_STAMP_DEFAULT, ""))
    End If
    ' 3. Built-in default
    If savedStamp = "" Then
        savedStamp = cDEFAULT_SECURITY_STAMP
    End If
    Settings_GetSecurityStampText = savedStamp
End Function

Public Function Settings_GetSkipFirstSlides() As Long
    Dim valStr As String
    Dim parsedValue As Long

    valStr = Trim$(GetSetting(cAPP_SUITE, cSEC_APP_PPT, cKEY_SKIP_FIRST_SLIDES, ""))

    If PL_TryParseLongInRange(valStr, 0, 999, parsedValue) Then
        Settings_GetSkipFirstSlides = parsedValue
        Exit Function
    End If

    ' Migrate the former one-cover-slide toggle when the new count is absent.
    valStr = Trim$(GetSetting(cAPP_SUITE, cSEC_APP_PPT, cKEY_SKIP_COVER_PAGE, ""))
    If StrComp(valStr, "True", vbTextCompare) = 0 Or StrComp(valStr, "1", vbBinaryCompare) = 0 Then
        Settings_GetSkipFirstSlides = 1
    End If
End Function

Private Function Settings_TryParseSingle(ByVal textVal As String, ByRef outVal As Single) As Boolean
    On Error GoTo SafeExit
    textVal = Trim$(textVal)
    If Len(textVal) = 0 Then Exit Function

    ' Replace any decimal comma with dot for European/comma locales
    Dim dotText As String
    dotText = Replace(textVal, ",", ".")

    ' Strict numeric format check: must contain only digits and at most one dot
    Dim i As Long, ch As String, dotCount As Long
    dotCount = 0
    For i = 1 To Len(dotText)
        ch = Mid$(dotText, i, 1)
        If ch = "." Then
            dotCount = dotCount + 1
            If dotCount > 1 Then Exit Function
        ElseIf ch < "0" Or ch > "9" Then
            Exit Function
        End If
    Next i

    If dotText = "." Then Exit Function

    Dim d As Double
    d = Val(dotText)
    If d < -3.4E+38 Or d > 3.4E+38 Then Exit Function

    outVal = CSng(d)
    Settings_TryParseSingle = True
    Exit Function

SafeExit:
    Settings_TryParseSingle = False
End Function

Public Function Settings_GetDividerTop() As Single
    Dim sVal As String
    sVal = Trim$(GetSetting(cAPP_SUITE, cSEC_APP_PPT, cKEY_DIVIDER_TOP, ""))
    Dim v As Single
    If Settings_TryParseSingle(sVal, v) Then
        If v >= 30! And v <= 150! Then
            Settings_GetDividerTop = v
            Exit Function
        End If
    End If
    Settings_GetDividerTop = cAUTO_DIVIDER_TOP
End Function

Public Function Settings_GetDividerWeight() As Single
    Dim sVal As String
    sVal = Trim$(GetSetting(cAPP_SUITE, cSEC_APP_PPT, cKEY_DIVIDER_WEIGHT, ""))
    Dim v As Single
    If Settings_TryParseSingle(sVal, v) Then
        If v >= 0.1! And v <= 6! Then
            Settings_GetDividerWeight = v
            Exit Function
        End If
    End If
    Settings_GetDividerWeight = cAUTO_DIVIDER_WEIGHT
End Function

Public Function Settings_GetDividerColor() As String
    Dim sVal As String
    sVal = Trim$(GetSetting(cAPP_SUITE, cSEC_APP_PPT, cKEY_DIVIDER_COLOR, ""))
    sVal = Settings_NormalizeHexColor(sVal)
    If sVal <> "" Then
        Settings_GetDividerColor = sVal
    Else
        Settings_GetDividerColor = cAUTO_DIVIDER_COLOR
    End If
End Function

Public Function Settings_GetDividerColorRGB() As Long
    Settings_GetDividerColorRGB = Settings_HexToRGB(Settings_GetDividerColor())
End Function

Public Function Settings_GetTitleFontSize() As Single
    Dim sVal As String
    sVal = Trim$(GetSetting(cAPP_SUITE, cSEC_APP_PPT, cKEY_TITLE_FONT_SIZE, ""))
    Dim v As Single
    If Settings_TryParseSingle(sVal, v) Then
        If v >= 8! And v <= 48! Then
            Settings_GetTitleFontSize = v
            Exit Function
        End If
    End If
    Settings_GetTitleFontSize = cAUTO_TITLE_FONT_SIZE
End Function

' ==============================================================================
' Settings Setters (PL_Suite only)
' ==============================================================================

Public Function Settings_SaveKoreanFont(ByVal fontName As String) As Boolean
    fontName = Trim$(fontName)
    If fontName = "" Then Exit Function

    SaveSetting cAPP_SUITE, cSEC_APP_PPT, cKEY_KOREAN_FONT, fontName
    Settings_SaveKoreanFont = True
End Function

Public Function Settings_SaveEnglishFont(ByVal fontName As String) As Boolean
    fontName = Trim$(fontName)
    If fontName = "" Then Exit Function

    SaveSetting cAPP_SUITE, cSEC_APP_PPT, cKEY_ENGLISH_FONT, fontName
    Settings_SaveEnglishFont = True
End Function

Public Function Settings_SaveSMTPServer(ByVal serverAddress As String) As Boolean
    serverAddress = Trim$(serverAddress)
    If serverAddress = "" Then Exit Function

    SaveSetting cAPP_SUITE, cSEC_APP_PPT, cKEY_SMTP_SERVER, serverAddress
    Settings_SaveSMTPServer = True
End Function

Public Function Settings_SaveSMTPPortText(ByVal portText As String) As Boolean
    portText = Trim$(portText)
    If Not Settings_IsValidPortText(portText) Then Exit Function

    SaveSetting cAPP_SUITE, cSEC_APP_PPT, cKEY_SMTP_PORT, CStr(CLng(portText))
    Settings_SaveSMTPPortText = True
End Function

Public Function Settings_SaveEmailDomain(ByVal domainName As String) As Boolean
    domainName = Trim$(domainName)
    If domainName = "" Then
        domainName = CStr(cAUTO_EMAIL_DOMAIN)
    ElseIf Left$(domainName, 1) <> "@" Then
        domainName = "@" & domainName
    End If

    SaveSetting cAPP_SUITE, cSEC_APP_PPT, cKEY_EMAIL_DOMAIN, domainName
    Settings_SaveEmailDomain = True
End Function

' An empty text removes the user's own stamp text, so the company default (or
' the built-in "Internal Use Only") applies again.
Public Function Settings_SaveSecurityStampText(ByVal stampText As String) As Boolean
    stampText = Trim$(stampText)
    If stampText = "" Then
        On Error Resume Next
        DeleteSetting cAPP_SUITE, cSEC_APP_PPT, cKEY_SECURITY_STAMP
        On Error GoTo 0
        Settings_SaveSecurityStampText = True
        Exit Function
    End If

    SaveSetting cAPP_SUITE, cSEC_APP_PPT, cKEY_SECURITY_STAMP, stampText
    Settings_SaveSecurityStampText = True
End Function

Public Sub Settings_SaveSkipFirstSlides(ByVal skipCount As Long)
    If skipCount < 0 Then skipCount = 0
    If skipCount > 999 Then skipCount = 999

    SaveSetting cAPP_SUITE, cSEC_APP_PPT, cKEY_SKIP_FIRST_SLIDES, CStr(skipCount)
End Sub

Public Function Settings_SaveDividerTop(ByVal topText As String) As Boolean
    Dim v As Single
    If Not Settings_TryParseSingle(topText, v) Then Exit Function
    If v < 30! Or v > 150! Then Exit Function

    SaveSetting cAPP_SUITE, cSEC_APP_PPT, cKEY_DIVIDER_TOP, CStr(v)
    Settings_SaveDividerTop = True
End Function

Public Function Settings_SaveDividerWeight(ByVal weightText As String) As Boolean
    Dim v As Single
    If Not Settings_TryParseSingle(weightText, v) Then Exit Function
    If v < 0.1! Or v > 6! Then Exit Function

    Dim sVal As String
    sVal = Replace(CStr(v), ",", ".")
    SaveSetting cAPP_SUITE, cSEC_APP_PPT, cKEY_DIVIDER_WEIGHT, sVal
    Settings_SaveDividerWeight = True
End Function

Public Function Settings_SaveDividerColor(ByVal colorText As String) As Boolean
    Dim norm As String
    norm = Settings_NormalizeHexColor(Trim$(colorText))
    If norm = "" Then Exit Function

    SaveSetting cAPP_SUITE, cSEC_APP_PPT, cKEY_DIVIDER_COLOR, norm
    Settings_SaveDividerColor = True
End Function

Public Function Settings_SaveTitleFontSize(ByVal sizeText As String) As Boolean
    Dim v As Single
    If Not Settings_TryParseSingle(sizeText, v) Then Exit Function
    If v < 8! Or v > 48! Then Exit Function

    SaveSetting cAPP_SUITE, cSEC_APP_PPT, cKEY_TITLE_FONT_SIZE, CStr(v)
    Settings_SaveTitleFontSize = True
End Function

Public Function Settings_GetRedHighlightColor() As String
    Dim sVal As String
    sVal = Trim$(GetSetting(cAPP_SUITE, cSEC_APP_PPT, cKEY_RED_HIGHLIGHT_COLOR, ""))
    sVal = Settings_NormalizeHexColor(sVal)
    If sVal <> "" Then
        Settings_GetRedHighlightColor = sVal
    Else
        Settings_GetRedHighlightColor = cAUTO_RED_HIGHLIGHT_COLOR
    End If
End Function

Public Function Settings_GetRedHighlightColorRGB() As Long
    Settings_GetRedHighlightColorRGB = Settings_HexToRGB(Settings_GetRedHighlightColor())
End Function

Public Function Settings_SaveRedHighlightColor(ByVal colorText As String) As Boolean
    Dim norm As String
    norm = Settings_NormalizeHexColor(Trim$(colorText))
    If norm = "" Then Exit Function

    SaveSetting cAPP_SUITE, cSEC_APP_PPT, cKEY_RED_HIGHLIGHT_COLOR, norm
    Settings_SaveRedHighlightColor = True
End Function

Public Function Settings_GetStampColor() As String
    Dim sVal As String
    sVal = Settings_NormalizeHexColor(Trim$(GetSetting(cAPP_SUITE, cSEC_APP_PPT, cKEY_STAMP_COLOR, "")))
    If sVal <> "" Then
        Settings_GetStampColor = sVal
    Else
        Settings_GetStampColor = cAUTO_STAMP_COLOR
    End If
End Function

Public Function Settings_GetStampColorRGB() As Long
    Settings_GetStampColorRGB = Settings_HexToRGB(Settings_GetStampColor())
End Function

Public Function Settings_SaveStampColor(ByVal colorText As String) As Boolean
    Dim norm As String
    norm = Settings_NormalizeHexColor(Trim$(colorText))
    If norm = "" Then Exit Function

    SaveSetting cAPP_SUITE, cSEC_APP_PPT, cKEY_STAMP_COLOR, norm
    Settings_SaveStampColor = True
End Function

' ---- Badge --------------------------------------------------------------
' Badge style: "number" (1, 2, 3), "upper" (A, B, C) or "lower" (a, b, c).
Public Function Settings_GetBadgeStyle() As String
    Dim sVal As String
    sVal = LCase$(Trim$(GetSetting(cAPP_SUITE, cSEC_APP_PPT, cKEY_BADGE_STYLE, "")))
    If sVal = "number" Or sVal = "upper" Or sVal = "lower" Then
        Settings_GetBadgeStyle = sVal
    Else
        Settings_GetBadgeStyle = cAUTO_BADGE_STYLE
    End If
End Function

Public Function Settings_SaveBadgeStyle(ByVal styleName As String) As Boolean
    styleName = LCase$(Trim$(styleName))
    If styleName <> "number" And styleName <> "upper" And styleName <> "lower" Then Exit Function
    SaveSetting cAPP_SUITE, cSEC_APP_PPT, cKEY_BADGE_STYLE, styleName
    Settings_SaveBadgeStyle = True
End Function

Public Function Settings_GetBadgeFillColor() As String
    Dim sVal As String
    sVal = Settings_NormalizeHexColor(Trim$(GetSetting(cAPP_SUITE, cSEC_APP_PPT, cKEY_BADGE_FILL_COLOR, "")))
    If sVal <> "" Then
        Settings_GetBadgeFillColor = sVal
    Else
        Settings_GetBadgeFillColor = cAUTO_BADGE_FILL_COLOR
    End If
End Function

Public Function Settings_SaveBadgeFillColor(ByVal colorText As String) As Boolean
    Dim norm As String
    norm = Settings_NormalizeHexColor(Trim$(colorText))
    If norm = "" Then Exit Function
    SaveSetting cAPP_SUITE, cSEC_APP_PPT, cKEY_BADGE_FILL_COLOR, norm
    Settings_SaveBadgeFillColor = True
End Function

' Badge width and height in inches (0.1 to 1).
Public Function Settings_GetBadgeSize() As Single
    Dim v As Single
    If Settings_TryParseSingle(Trim$(GetSetting(cAPP_SUITE, cSEC_APP_PPT, cKEY_BADGE_SIZE, "")), v) Then
        If v >= 0.1! And v <= 1! Then
            Settings_GetBadgeSize = v
            Exit Function
        End If
    End If
    Settings_GetBadgeSize = cAUTO_BADGE_SIZE
End Function

Public Function Settings_SaveBadgeSize(ByVal sizeText As String) As Boolean
    Dim v As Single
    If Not Settings_TryParseSingle(sizeText, v) Then Exit Function
    If v < 0.1! Or v > 1! Then Exit Function
    SaveSetting cAPP_SUITE, cSEC_APP_PPT, cKEY_BADGE_SIZE, Replace(CStr(v), ",", ".")
    Settings_SaveBadgeSize = True
End Function

' ---- Table Lines --------------------------------------------------------
Public Function Settings_GetTableLineColor() As String
    Dim sVal As String
    sVal = Settings_NormalizeHexColor(Trim$(GetSetting(cAPP_SUITE, cSEC_APP_PPT, cKEY_TABLE_LINE_COLOR, "")))
    If sVal <> "" Then
        Settings_GetTableLineColor = sVal
    Else
        Settings_GetTableLineColor = cAUTO_TABLE_LINE_COLOR
    End If
End Function

Public Function Settings_SaveTableLineColor(ByVal colorText As String) As Boolean
    Dim norm As String
    norm = Settings_NormalizeHexColor(Trim$(colorText))
    If norm = "" Then Exit Function
    SaveSetting cAPP_SUITE, cSEC_APP_PPT, cKEY_TABLE_LINE_COLOR, norm
    Settings_SaveTableLineColor = True
End Function

' Line weight in points (0.25 to 6).
Public Function Settings_GetTableLineWeight() As Single
    Dim v As Single
    If Settings_TryParseSingle(Trim$(GetSetting(cAPP_SUITE, cSEC_APP_PPT, cKEY_TABLE_LINE_WEIGHT, "")), v) Then
        If v >= 0.25! And v <= 6! Then
            Settings_GetTableLineWeight = v
            Exit Function
        End If
    End If
    Settings_GetTableLineWeight = cAUTO_TABLE_LINE_WEIGHT
End Function

Public Function Settings_SaveTableLineWeight(ByVal weightText As String) As Boolean
    Dim v As Single
    If Not Settings_TryParseSingle(weightText, v) Then Exit Function
    If v < 0.25! Or v > 6! Then Exit Function
    SaveSetting cAPP_SUITE, cSEC_APP_PPT, cKEY_TABLE_LINE_WEIGHT, Replace(CStr(v), ",", ".")
    Settings_SaveTableLineWeight = True
End Function

Public Function Settings_GetPageNumberFormat() As Long
    Dim sVal As String
    sVal = Trim$(GetSetting(cAPP_SUITE, cSEC_APP_PPT, cKEY_PAGE_NUMBER_FORMAT, ""))
    Dim v As Long
    If IsNumeric(sVal) Then
        v = CLng(sVal)
        If v >= 1 And v <= 4 Then
            Settings_GetPageNumberFormat = v
            Exit Function
        End If
    End If
    Settings_GetPageNumberFormat = cAUTO_PAGE_NUMBER_FORMAT
End Function

Public Function Settings_SavePageNumberFormat(ByVal fmt As Long) As Boolean
    If fmt < 1 Or fmt > 4 Then Exit Function

    SaveSetting cAPP_SUITE, cSEC_APP_PPT, cKEY_PAGE_NUMBER_FORMAT, CStr(fmt)
    Settings_SavePageNumberFormat = True
End Function

Public Function Settings_NormalizeHexColor(ByVal hexOrName As String) As String
    hexOrName = Trim$(hexOrName)
    If hexOrName = "" Then Exit Function
    
    Select Case LCase$(hexOrName)
        Case "black": Settings_NormalizeHexColor = "#000000": Exit Function
        Case "white": Settings_NormalizeHexColor = "#FFFFFF": Exit Function
        Case "red":   Settings_NormalizeHexColor = "#DC3232": Exit Function
        Case "blue":  Settings_NormalizeHexColor = "#0066CC": Exit Function
        Case "navy":  Settings_NormalizeHexColor = "#002060": Exit Function
        Case "gray", "grey": Settings_NormalizeHexColor = "#808080": Exit Function
    End Select
    
    If Left$(hexOrName, 1) = "#" Then hexOrName = Mid$(hexOrName, 2)
    If Len(hexOrName) = 6 Then
        Dim i As Long, ch As String
        For i = 1 To 6
            ch = Mid$(hexOrName, i, 1)
            If InStr(1, "0123456789ABCDEFabcdef", ch) = 0 Then Exit Function
        Next i
        Settings_NormalizeHexColor = "#" & UCase$(hexOrName)
    End If
End Function

' VBA color value (&H00BBGGRR) to "#RRGGBB".
Public Function Settings_RGBToHex(ByVal rgbColor As Long) As String
    Dim r As Long, g As Long, b As Long
    r = rgbColor And &HFF&
    g = (rgbColor \ &H100&) And &HFF&
    b = (rgbColor \ &H10000) And &HFF&
    Settings_RGBToHex = "#" & Right$("0" & Hex$(r), 2) & Right$("0" & Hex$(g), 2) & Right$("0" & Hex$(b), 2)
End Function

Public Function Settings_HexToRGB(ByVal hexColor As String) As Long
    hexColor = Settings_NormalizeHexColor(hexColor)
    If hexColor = "" Then hexColor = "#000000"
    
    Dim r As Long, g As Long, b As Long
    r = CLng("&H" & Mid$(hexColor, 2, 2))
    g = CLng("&H" & Mid$(hexColor, 4, 2))
    b = CLng("&H" & Mid$(hexColor, 6, 2))
    Settings_HexToRGB = RGB(r, g, b)
End Function

' ==============================================================================
' Helper Validation Functions
' ==============================================================================

Public Function Settings_IsValidPortText(ByVal portText As String) As Boolean
    Dim portNumber As Long

    portText = Trim$(portText)
    If portText = "" Then Exit Function
    If portText Like "*[!0-9]*" Then Exit Function

    On Error GoTo SafeExit
    portNumber = CLng(portText)
    Settings_IsValidPortText = (portNumber >= 1 And portNumber <= 65535)

SafeExit:
End Function

Public Function Settings_NormalizeEmailList(ByVal emailList As String) As String
    Dim parts As Variant
    Dim part As Variant
    Dim emailAddress As String
    Dim normalized As String

    emailList = Trim$(emailList)
    If emailList = "" Then Exit Function

    parts = Split(emailList, ",")
    For Each part In parts
        emailAddress = Trim$(CStr(part))
        If emailAddress <> "" Then
            If Not Settings_IsValidEmail(emailAddress) Then
                Settings_NormalizeEmailList = ""
                Exit Function
            End If

            If normalized <> "" Then normalized = normalized & ", "
            normalized = normalized & emailAddress
        End If
    Next part

    Settings_NormalizeEmailList = normalized
End Function

Public Function Settings_IsValidEmail(ByVal emailAddress As String) As Boolean
    Dim atPos As Long
    Dim dotPos As Long

    emailAddress = Trim$(emailAddress)
    If emailAddress = "" Then Exit Function
    If InStr(1, emailAddress, " ", vbBinaryCompare) > 0 Then Exit Function

    atPos = InStr(1, emailAddress, "@", vbBinaryCompare)
    If atPos = 0 Or atPos <> InStrRev(emailAddress, "@") Then Exit Function

    If atPos > 1 And atPos < Len(emailAddress) Then
        dotPos = InStr(atPos, emailAddress, ".", vbBinaryCompare)
        Settings_IsValidEmail = (dotPos > atPos + 1 And dotPos < Len(emailAddress))
    Else
        Settings_IsValidEmail = False
    End If
End Function

' ==============================================================================
' One-time move from the old PLToolsPPTAddin\Settings location
' ==============================================================================
' Earlier versions (and the Excel installer before 2026-11-21) wrote every
' value to HKCU\...\PLToolsPPTAddin\Settings as well, and the getters fell back
' to it. The add-in now reads and writes PL_Suite only. Called before defaults
' are written, so a value the user only has in the old location is not hidden
' by a fresh default.
'
' Each entry copies a value only when the old read order would have used it:
' its PL_Suite target is empty and, for the security stamp, the company
' default (App_PPT\SecurityStampDefault) is empty too. The values the user sees
' therefore do not change. Only the old Settings section is deleted, and only
' after every copy succeeded. Returns False on any error: the old section is
' then left in place, and the caller must not write defaults, which would hide
' the old values from the next start's retry.
'
' The registry app/section names are parameters so a test can run the same
' code against throw-away names.
' One-time copy of the values PowerPoint shared with other PL Suite apps in
' PL_Suite\Common (fonts, SMTP server and port, email domain, company stamp
' text) into PL_Suite\App_PPT, so a PC set up before 1.5.2 keeps its values.
' A value already in App_PPT is kept. Common is left untouched (other apps
' still use it). The CommonImported marker makes this run once; after that,
' changes in Common no longer reach PowerPoint. Returns False on any error,
' leaving the marker unset for the next start's retry.
Public Function Settings_ImportCommonOnce() As Boolean
    Settings_ImportCommonOnce = Settings_ImportCommonFrom(cAPP_SUITE)
End Function

Public Function Settings_ImportCommonFrom(ByVal suiteApp As String) As Boolean
    On Error GoTo SafeExit

    If GetSetting(suiteApp, cSEC_APP_PPT, cKEY_COMMON_IMPORTED, "") = "1" Then
        Settings_ImportCommonFrom = True
        Exit Function
    End If

    Dim keys As Variant
    keys = Array(cKEY_KOREAN_FONT, cKEY_ENGLISH_FONT, cKEY_SMTP_SERVER, cKEY_SMTP_PORT, _
                 cKEY_EMAIL_DOMAIN, cKEY_SECURITY_STAMP_DEFAULT)
    Dim i As Long
    Dim commonValue As String
    For i = LBound(keys) To UBound(keys)
        commonValue = Trim$(GetSetting(suiteApp, cSEC_COMMON, CStr(keys(i)), ""))
        If commonValue <> "" Then
            If Trim$(GetSetting(suiteApp, cSEC_APP_PPT, CStr(keys(i)), "")) = "" Then
                SaveSetting suiteApp, cSEC_APP_PPT, CStr(keys(i)), commonValue
            End If
        End If
    Next i

    SaveSetting suiteApp, cSEC_APP_PPT, cKEY_COMMON_IMPORTED, "1"
    Settings_ImportCommonFrom = True

SafeExit:
End Function

Public Function Settings_MigrateLegacyRegistry() As Boolean
    Settings_MigrateLegacyRegistry = Settings_MigrateLegacyRegistryFrom(cAPP_NAME_LEGACY, cSECTION_LEGACY, cAPP_SUITE)
End Function

Public Function Settings_MigrateLegacyRegistryFrom(ByVal legacyApp As String, ByVal legacySection As String, _
                                                   ByVal suiteApp As String) As Boolean
    On Error GoTo SafeExit

    ' GetAllSettings returns Empty (no error) when the section does not exist.
    Dim legacyValues As Variant
    legacyValues = GetAllSettings(legacyApp, legacySection)
    If IsEmpty(legacyValues) Then
        Settings_MigrateLegacyRegistryFrom = True
        Exit Function
    End If

    ' Old key | PL_Suite section | PL_Suite key | section blocking it | key blocking it
    Dim map As Variant
    map = Array( _
        Array(cKEY_KOREAN_FONT, cSEC_APP_PPT, cKEY_KOREAN_FONT, "", ""), _
        Array(cKEY_ENGLISH_FONT, cSEC_APP_PPT, cKEY_ENGLISH_FONT, "", ""), _
        Array(cKEY_SMTP_SERVER, cSEC_APP_PPT, cKEY_SMTP_SERVER, "", ""), _
        Array(cKEY_SMTP_PORT, cSEC_APP_PPT, cKEY_SMTP_PORT, "", ""), _
        Array(cKEY_EMAIL_DOMAIN, cSEC_APP_PPT, cKEY_EMAIL_DOMAIN, "", ""), _
        Array(cKEY_SECURITY_STAMP, cSEC_APP_PPT, cKEY_SECURITY_STAMP, cSEC_APP_PPT, cKEY_SECURITY_STAMP_DEFAULT), _
        Array(cKEY_SKIP_FIRST_SLIDES, cSEC_APP_PPT, cKEY_SKIP_FIRST_SLIDES, "", ""), _
        Array(cKEY_SKIP_COVER_PAGE, cSEC_APP_PPT, cKEY_SKIP_COVER_PAGE, "", ""), _
        Array(cKEY_DIVIDER_TOP, cSEC_APP_PPT, cKEY_DIVIDER_TOP, "", ""), _
        Array(cKEY_DIVIDER_WEIGHT, cSEC_APP_PPT, cKEY_DIVIDER_WEIGHT, "", ""), _
        Array(cKEY_DIVIDER_COLOR, cSEC_APP_PPT, cKEY_DIVIDER_COLOR, "", ""), _
        Array(cKEY_TITLE_FONT_SIZE, cSEC_APP_PPT, cKEY_TITLE_FONT_SIZE, "", ""), _
        Array(cKEY_RED_HIGHLIGHT_COLOR, cSEC_APP_PPT, cKEY_RED_HIGHLIGHT_COLOR, "", ""), _
        Array(cKEY_PAGE_NUMBER_FORMAT, cSEC_APP_PPT, cKEY_PAGE_NUMBER_FORMAT, "", ""))

    Dim i As Long
    Dim entry As Variant
    Dim oldValue As String
    For i = LBound(map) To UBound(map)
        entry = map(i)
        oldValue = Trim$(GetSetting(legacyApp, legacySection, CStr(entry(0)), ""))
        If oldValue <> "" Then
            If Trim$(GetSetting(suiteApp, CStr(entry(1)), CStr(entry(2)), "")) = "" Then
                If CStr(entry(3)) = "" Then
                    SaveSetting suiteApp, CStr(entry(1)), CStr(entry(2)), oldValue
                ElseIf Trim$(GetSetting(suiteApp, CStr(entry(3)), CStr(entry(4)), "")) = "" Then
                    SaveSetting suiteApp, CStr(entry(1)), CStr(entry(2)), oldValue
                End If
            End If
        End If
    Next i

    DeleteSetting legacyApp, legacySection
    Settings_MigrateLegacyRegistryFrom = True

SafeExit:
End Function
