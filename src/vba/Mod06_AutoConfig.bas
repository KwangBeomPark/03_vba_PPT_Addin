Attribute VB_Name = "Mod06_AutoConfig"
Option Explicit

Public Const cAUTO_KOREAN_FONT As String = "Malgun Gothic"
Public Const cAUTO_ENGLISH_FONT As String = "Arial Narrow"
Public Const cAUTO_SMTP_SERVER As String = ""
Public Const cAUTO_SMTP_PORT As Long = 25
Public Const cAUTO_EMAIL_DOMAIN As String = ""
Public Const cAUTO_DIVIDER_TOP As Single = 36!
Public Const cAUTO_DIVIDER_WEIGHT As Single = 0.25!
Public Const cAUTO_DIVIDER_COLOR As String = "#000000"
Public Const cAUTO_TITLE_FONT_SIZE As Single = 18!
Public Const cAUTO_RED_HIGHLIGHT_COLOR As String = "#DC3232"
Public Const cAUTO_PAGE_NUMBER_FORMAT As Long = 1
Public Const cAUTO_STAMP_COLOR As String = "#808080"
Public Const cAUTO_BADGE_SHAPE As String = "circle"
Public Const cAUTO_BADGE_FILL_COLOR As String = "#C00000"
Public Const cAUTO_BADGE_TEXT_COLOR As String = "#FFFFFF"
Public Const cAUTO_BADGE_SIZE As Single = 0.2!
Public Const cAUTO_BADGE_STYLE As String = "number"

Public Function AutoConfig_GetSenderEmail() As String
    ' Developer can customize how the sender email is generated based on their company environment.
    Dim uName As String
    Dim sDomain As String
    
    sDomain = Settings_GetEmailDomain()
    If sDomain = "" Then Exit Function
    
    uName = Environ("USERNAME")
    If uName = "" Then uName = "unknown.user"
    AutoConfig_GetSenderEmail = LCase$(uName) & sDomain
End Function

Public Sub AutoConfig_InitializeDefaults()
    ' Initialize default settings only when the registry value does not yet exist.
    ' Note: Settings_Get* return their built-in default and never "", so we probe the
    ' raw registry value directly to distinguish "unset" from "set to empty".
    On Error GoTo SafeExit

    ' First copy, once, the values this PC had in PL_Suite\Common (shared with
    ' other PL Suite apps before 1.5.2). It goes before the old-location move
    ' because the add-in used to read PL_Suite before PLToolsPPTAddin\Settings,
    ' so a Common value is the one the user actually had in effect.
    If Not Settings_ImportCommonOnce() Then Exit Sub

    ' Then move values the user only has in the old PLToolsPPTAddin\Settings
    ' location; writing defaults first would hide them. If the move failed, the
    ' old values are still there for the next start's retry, so write no
    ' defaults now (the getters fall back to the built-in defaults anyway).
    If Not Settings_MigrateLegacyRegistry() Then Exit Sub

    If GetSetting(cAPP_SUITE, cSEC_APP_PPT, "KoreanFont", "") = "" Then
        Call Settings_SaveKoreanFont(cAUTO_KOREAN_FONT)
    End If

    If GetSetting(cAPP_SUITE, cSEC_APP_PPT, "EnglishFont", "") = "" Then
        Call Settings_SaveEnglishFont(cAUTO_ENGLISH_FONT)
    End If

    If GetSetting(cAPP_SUITE, cSEC_APP_PPT, "SMTPPort", "") = "" Then
        Call Settings_SaveSMTPPortText(CStr(cAUTO_SMTP_PORT))
    End If

    If GetSetting(cAPP_SUITE, cSEC_APP_PPT, "EmailDomain", "") = "" Then
        Call Settings_SaveEmailDomain(cAUTO_EMAIL_DOMAIN)
    End If

SafeExit:
End Sub
