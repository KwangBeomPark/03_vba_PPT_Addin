Attribute VB_Name = "Mod_RibbonState"
Option Explicit

' Global variables for Ribbon State
Public g_Ribbon As IRibbonUI
Public g_bOutline As Boolean
Public g_bHighQuality As Boolean       ' True = PNG (high quality), False = JPG (smaller)
Public g_sSlideNumbers As String       ' "All", a range like "1-5", or a list like "1,3,5"
Public g_sEmailSubject As String
Public g_lWidth As Long
Public g_sKoreanFont As String
Public g_sEnglishFont As String
Public g_sSMTPServer As String
Public g_lSMTPPort As Long
Public g_sEmailDomain As String
Public g_bAttachPPT As Boolean
Public g_sSecurityStamp As String

Private bInitialized As Boolean
Private m_appEvents As Cls_AppEvents

' Last command's result text. Not shown on the ribbon (a status label there
' widened its group); kept for the live tests, which read it through
' RibbonState_GetToolStatus. Progress text is cleared when the command ends.
Private m_sToolStatus As String
Private m_bToolStatusIsProgress As Boolean

' PL Tools tab > Add Title > Title Size: the preset toggles carry the size in
' their id (tglTitleSize18 -> 18).
Private Const cTITLE_SIZE_PREFIX As String = "tglTitleSize"
' Divider presets carry the value in their id: tglDividerTop45 -> 45 pt,
' tglDividerWeight075 -> 0.75 pt (hundredths); tglPageFormat3 -> format 3.
Private Const cDIVIDER_TOP_PREFIX As String = "tglDividerTop"
Private Const cDIVIDER_WEIGHT_PREFIX As String = "tglDividerWeight"
Private Const cPAGE_FORMAT_PREFIX As String = "tglPageFormat"
' Color presets carry the color in their id (tglTitleColor_002060 -> #002060).
Private Const cTITLE_COLOR_PREFIX As String = "tglTitleColor_"
Private Const cHIGHLIGHT_COLOR_PREFIX As String = "tglHighlightColor_"
Private Const cSTAMP_COLOR_PREFIX As String = "tglStampColor_"
' Badge presets: style name, color or size (hundredths of an inch) in the id.
Private Const cBADGE_FILL_PREFIX As String = "tglBadgeFill_"
Private Const cBADGE_SIZE_PREFIX As String = "tglBadgeSize"
Private Const cBADGE_STYLE_PREFIX As String = "tglBadgeStyle_"
' Table line presets: color, or weight in hundredths of a point (tglTableWeight075).
Private Const cTABLE_COLOR_PREFIX As String = "tglTableColor_"
Private Const cTABLE_WEIGHT_PREFIX As String = "tglTableWeight"
' Font menus (Apply Font > Font Settings) are built at run time.
Private Const cRIBBON_NS As String = "http://schemas.microsoft.com/office/2009/07/customui"
Private Const cMAX_FONT_MENU_ITEMS As Long = 14

Public Sub Ribbon_onLoad(ribbon As IRibbonUI)
    If Not ribbon Is Nothing Then
        Set g_Ribbon = ribbon
    End If
    
    ' Set Defaults
    g_bOutline = False
    g_bHighQuality = True
    g_bAttachPPT = False
    g_sSlideNumbers = "All"
    g_sEmailSubject = ""
    g_lWidth = 1000

    ' Move any old PLToolsPPTAddin\Settings values once, then fill empty
    ' registry values with defaults. Settings come only from PL_Suite, entered
    ' in the add-in or written by the Excel installer.
    Call AutoConfig_InitializeDefaults
    
    LoadSettingsGlobals

    bInitialized = True

    ' Non-blocking: sends an async request at most once a day. The response is
    ' picked up later by EnsureInitialized, which every ribbon callback calls,
    ' and by the PowerPoint events below (a click on a slide or shape, another
    ' window), so a new version shows on the Home tab before PL Tools is used.
    Call Update_StartBackgroundCheck
    Call RibbonState_HookAppEvents

    ' Invalidate to refresh UI
    If Not g_Ribbon Is Nothing Then
        g_Ribbon.Invalidate
    End If
End Sub

Public Sub EnsureInitialized()
    If Not bInitialized Then
        On Error Resume Next
        g_bOutline = False
        g_bHighQuality = True
        g_bAttachPPT = False
        g_sSlideNumbers = "All"
        g_sEmailSubject = ""
        g_lWidth = 1000
        Call AutoConfig_InitializeDefaults
        Call LoadSettingsGlobals
        bInitialized = True
        On Error GoTo 0
    End If

    Call Update_PollBackgroundCheck
End Sub

Private Sub LoadSettingsGlobals()
    g_sKoreanFont = Settings_GetKoreanFont()
    g_sEnglishFont = Settings_GetEnglishFont()
    g_sSMTPServer = Settings_GetSMTPServer()
    g_lSMTPPort = Settings_GetSMTPPort()
    g_sEmailDomain = Settings_GetEmailDomain()
    g_sSecurityStamp = Settings_GetSecurityStampText()
End Sub

Private Sub InvalidateSettingsControls()
    If g_Ribbon Is Nothing Then Exit Sub

    g_Ribbon.InvalidateControl "txtEmailDomain"
    g_Ribbon.InvalidateControl "txtSMTPServer"
    g_Ribbon.InvalidateControl "txtSMTPPort"
    g_Ribbon.InvalidateControl "btnStampText"
    g_Ribbon.InvalidateControl "dmAsianFont"
    g_Ribbon.InvalidateControl "dmEnglishFont"
    Call InvalidateColorControls
    Call InvalidateDividerControls
    Call InvalidatePageNumberFormatControls
    Call InvalidateTableControls
    g_Ribbon.InvalidateControl "btnApplyFont"
    g_Ribbon.InvalidateControl "btnApplyFontCurrentSlide"
    g_Ribbon.InvalidateControl "btnApplyFontMain"
    g_Ribbon.InvalidateControl "btnApplyFontMasters"
    Call RibbonState_InvalidateNotesButtons
End Sub

' =======================================================
' Settings-menu Toggle Callbacks (Outline / Attach PPT / Quality)
' =======================================================
Public Sub GetPressed_tgl(control As IRibbonControl, ByRef returnedVal)
    Call EnsureInitialized
    Select Case control.Id
        Case "tglOutline": returnedVal = g_bOutline
        Case "tglAttachPPT": returnedVal = g_bAttachPPT
        Case "tglQuality": returnedVal = g_bHighQuality
    End Select
End Sub

Public Sub OnAction_tgl(control As IRibbonControl, pressed As Boolean)
    Call EnsureInitialized
    Select Case control.Id
        Case "tglOutline": g_bOutline = pressed
        Case "tglAttachPPT": g_bAttachPPT = pressed
        Case "tglQuality"
            ' Pressed = PNG (high quality); unpressed = JPG (smaller).
            g_bHighQuality = pressed
    End Select
End Sub

' =======================================================
' Slide Width Toggle Callbacks (radio-style: 800/1000/1200/1400)
' =======================================================
Public Sub GetPressed_width(control As IRibbonControl, ByRef returnedVal)
    Call EnsureInitialized
    Select Case control.Id
        Case "tglW800": returnedVal = (g_lWidth = 800)
        Case "tglW1000": returnedVal = (g_lWidth = 1000)
        Case "tglW1200": returnedVal = (g_lWidth = 1200)
        Case "tglW1400": returnedVal = (g_lWidth = 1400)
    End Select
End Sub

Public Sub OnAction_width(control As IRibbonControl, pressed As Boolean)
    Call EnsureInitialized
    ' Selecting any width sets it; pressing the active one keeps it (radio).
    Select Case control.Id
        Case "tglW800": g_lWidth = 800
        Case "tglW1000": g_lWidth = 1000
        Case "tglW1200": g_lWidth = 1200
        Case "tglW1400": g_lWidth = 1400
    End Select

    ' Refresh all four toggles so only the chosen one stays pressed.
    If Not g_Ribbon Is Nothing Then
        g_Ribbon.InvalidateControl "tglW800"
        g_Ribbon.InvalidateControl "tglW1000"
        g_Ribbon.InvalidateControl "tglW1200"
        g_Ribbon.InvalidateControl "tglW1400"
    End If
End Sub

' =======================================================
' Slide Numbers EditBox Callbacks ("All" / "1-5" / "1,3,5")
' =======================================================
Public Sub GetText_SlideNumbers(control As IRibbonControl, ByRef returnedVal)
    Call EnsureInitialized
    returnedVal = g_sSlideNumbers
End Sub

Public Sub OnChange_SlideNumbers(control As IRibbonControl, text As String)
    Call EnsureInitialized

    Dim t As String
    t = Trim$(text)
    If t = "" Then t = "All"

    If PL_IsValidSlideNumberList(t) Then
        g_sSlideNumbers = t
    Else
        PL_MsgBox "Enter 'All', a range like 1-5, or a list like 1,3,5." & vbCrLf & _
               "Each slide number must be between 1 and 100000.", vbExclamation, "Slide Numbers"
    End If

    ' Reflect the accepted/reverted value.
    If Not g_Ribbon Is Nothing Then
        g_Ribbon.InvalidateControl "txtSlideNumbers"
    End If
End Sub


' =======================================================
' Button Callback
' =======================================================
Public Sub OnAction_SendSlides(control As IRibbonControl)
    Call BeginCommand

    If Presentations.Count = 0 Then
        PL_MsgBox "No presentation is currently open.", vbExclamation, "Error"
        Exit Sub
    End If

    Dim pres As Presentation
    Set pres = ActivePresentation

    ' Expand the Slides box ("All" / "1-5" / "1,3,5") against the deck.
    Dim resolved As String
    resolved = PL_ExpandSlideNumbers(g_sSlideNumbers, pres.Slides.Count)

    If resolved <> "All" And resolved = "" Then
        PL_MsgBox "The Slides field (" & g_sSlideNumbers & ") does not match any slide " & _
               "in this presentation (1-" & pres.Slides.Count & ")." & vbCrLf & _
               "Enter 'All', a range like 1-5, or a list like 1,3,5.", vbExclamation, "Slide Numbers"
        Exit Sub
    End If

    ' Send to the current user using default subject "[PL Tools] <Title>" and no body prompt.
    g_sEmailSubject = PL_GetDefaultSubject(pres)
    Call ppt_MainEngine(g_lWidth, g_bOutline, g_bAttachPPT, g_sEmailSubject, False, "", _
                        AutoConfig_GetSenderEmail(), resolved, g_bHighQuality)
End Sub

' Send using the [PL_TOOLS_EMAIL] config stored in Slide 1, 2, or 3 notes.
Public Sub OnAction_SendViaNotes(control As IRibbonControl)
    Call BeginCommand
    Select Case control.Id
        Case "btnSendViaNotes1": Call NotesEmail_ProcessAndSend(1)
        Case "btnSendViaNotes2": Call NotesEmail_ProcessAndSend(2)
        Case "btnSendViaNotes3": Call NotesEmail_ProcessAndSend(3)
        Case Else: Call NotesEmail_ProcessAndSend(1)
    End Select
End Sub

' Office asks for the menu contents each time the user drops it, so the three
' slide labels are rebuilt from the active presentation at that moment.
Public Sub GetContent_SendViaNotes(control As IRibbonControl, ByRef returnedVal)
    Call EnsureInitialized
    returnedVal = NotesEmail_BuildSendViaNotesMenu()
End Sub

Public Sub RibbonState_InvalidateNotesButtons()
    If g_Ribbon Is Nothing Then Exit Sub
    g_Ribbon.InvalidateControl "mnuSendViaNotes"
End Sub

' =======================================================
' Subject EditBox Callbacks
' =======================================================
Public Sub GetText_Subject(control As IRibbonControl, ByRef returnedVal)
    If Not bInitialized Then Exit Sub
    If g_sEmailSubject = "" Then
        Dim pres As Presentation
        On Error Resume Next
        Set pres = ActivePresentation
        On Error GoTo 0
        If Not pres Is Nothing Then
            g_sEmailSubject = PL_GetDefaultSubject(pres)
        End If
    End If
    returnedVal = g_sEmailSubject
End Sub

' EnsureInitialized rather than a bInitialized guard: bailing out here discarded
' the typed subject while the edit box went on displaying it, and the next Send
' initialized the globals and mailed with an empty subject.
Public Sub OnChange_Subject(control As IRibbonControl, text As String)
    Call EnsureInitialized
    g_sEmailSubject = text
End Sub

' =======================================================
' Font Button Callbacks
' =======================================================
Public Sub GetSupertip_FontBtn(control As IRibbonControl, ByRef returnedVal)
    Call EnsureInitialized

    If control.Id = "btnApplyFontCurrentSlide" Or control.Id = "btnApplyFontMain" Then
        returnedVal = "Applies the configured fonts only to the slide currently being viewed or selected." & vbCrLf & _
                      "  - Asian Font: " & g_sKoreanFont & vbCrLf & _
                      "  - English Font: " & g_sEnglishFont
    ElseIf control.Id = "btnApplyFontMasters" Then
        returnedVal = "Applies the configured fonts to all slide masters and custom layouts." & vbCrLf & _
                      "  - Asian Font: " & g_sKoreanFont & vbCrLf & _
                      "  - English Font: " & g_sEnglishFont
    Else
        returnedVal = "Applies the configured fonts to all slides." & vbCrLf & _
                      "  - Asian Font: " & g_sKoreanFont & vbCrLf & _
                      "  - English Font: " & g_sEnglishFont
    End If
End Sub

Public Sub OnAction_ApplyFont(control As IRibbonControl)
    Call BeginCommand
    Call ApplyFontToAllText
End Sub

Public Sub OnAction_ApplyFontCurrentSlide(control As IRibbonControl)
    Call BeginCommand
    Call ApplyFontToCurrentSlide
End Sub

Public Sub OnAction_ApplyFontMasters(control As IRibbonControl)
    Call BeginCommand
    Call ApplyFontToSlideMasters
End Sub

Public Sub OnAction_RedSelectedMinus(control As IRibbonControl)
    Call BeginCommand
    Call ApplyRedSelectedMinus
End Sub

Public Sub OnAction_RedSelectedUp(control As IRibbonControl)
    Call BeginCommand
    Call ApplyRedSelectedUp
End Sub

' =======================================================
' ImgSave Button Callback
' =======================================================
Public Sub OnAction_ImgSave(control As IRibbonControl)
    Call BeginCommand
    Call ExportVisibleSlidesAsImages
End Sub

' Copy Slide uses the Slide Width of the Send group (g_lWidth), like Send to me and
' Export Images; CopyCurrentSlideAsPng reads it when no width is passed.
Public Sub OnAction_CopySlidePng(control As IRibbonControl)
    Call BeginCommand
    Call CopyCurrentSlideAsPng
End Sub

' =======================================================
' Last Command Result (internal; no ribbon control)
' =======================================================
Public Sub RibbonState_SetToolStatus(ByVal statusText As String, Optional ByVal isProgress As Boolean = False)
    m_sToolStatus = statusText
    m_bToolStatusIsProgress = isProgress
End Sub

Public Sub RibbonState_ClearProgressStatus()
    If m_bToolStatusIsProgress Then RibbonState_SetToolStatus "", False
End Sub

' Called as each command starts, so a command that fails with a dialog does not
' leave the previous command's success message on the ribbon.
Private Sub BeginCommand()
    Call EnsureInitialized
    Call PL_ResetCancelState
    If Len(m_sToolStatus) > 0 Then RibbonState_SetToolStatus "", False
End Sub

Public Function RibbonState_GetToolStatus() As String
    RibbonState_GetToolStatus = m_sToolStatus
End Function

' =======================================================
' Settings Callbacks
' =======================================================
Public Sub GetText_Settings(control As IRibbonControl, ByRef returnedVal)
    Call EnsureInitialized

    Select Case control.Id
        Case "txtEmailDomain"
            returnedVal = g_sEmailDomain
        Case "txtSMTPServer"
            returnedVal = g_sSMTPServer
        Case "txtSMTPPort"
            returnedVal = CStr(g_lSMTPPort)
    End Select
End Sub

Public Sub OnChange_SettingsText(control As IRibbonControl, text As String)
    Call EnsureInitialized

    Select Case control.Id
        Case "txtEmailDomain"
            If Settings_SaveEmailDomain(text) Then
                LoadSettingsGlobals
            End If
        Case "txtSMTPServer"
            If Settings_SaveSMTPServer(text) Then
                LoadSettingsGlobals
            Else
                PL_MsgBox "SMTP Server cannot be empty.", vbExclamation, "SMTP Setting"
            End If
        Case "txtSMTPPort"
            If Settings_SaveSMTPPortText(text) Then
                LoadSettingsGlobals
            Else
                PL_MsgBox "SMTP Port must be a number from 1 to 65535.", vbExclamation, "SMTP Setting"
            End If
    End Select

    ' InvalidateSettingsControls, not just this one control: the Apply Font
    ' supertips quote the configured font names and would otherwise keep
    ' reporting the old ones for the rest of the session.
    If Not g_Ribbon Is Nothing Then
        g_Ribbon.InvalidateControl control.Id
        Call InvalidateSettingsControls
    End If
End Sub

' =======================================================
' Update & Settings Group Callbacks
' =======================================================
Public Sub GetLabel_UpdateGroup(control As IRibbonControl, ByRef returnedVal)
    Call EnsureInitialized
    returnedVal = "Update (v" & PL_TOOLS_VERSION & ")"
End Sub

Public Sub GetLabel_SettingsGroup(control As IRibbonControl, ByRef returnedVal)
    Call EnsureInitialized
    returnedVal = "PL Tools Settings (Current Version " & PL_TOOLS_VERSION & ")"
End Sub

' Note: lblPLToolsVersion was merged into grpPLToolsSettings group header.

Public Sub OnAction_CheckForUpdates(control As IRibbonControl)
    Call BeginCommand
    Call Update_CheckForLatestRelease
End Sub

' Update button: always on the PL Tools tab. Once a newer version is known it
' reads New vX.Y.Z with a red "!" icon, and a copy of it appears on the Home tab
' (GetVisible_HomeUpdate), because the PL Tools tab is not always open.
Public Sub GetVisible_HomeUpdate(control As IRibbonControl, ByRef returnedVal)
    Call EnsureInitialized
    returnedVal = Update_IsNewerVersionKnown()
End Sub

Public Sub GetLabel_HomeUpdate(control As IRibbonControl, ByRef returnedVal)
    Call EnsureInitialized
    returnedVal = RibbonState_HomeUpdateLabel()
End Sub

Public Sub GetImage_HomeUpdate(control As IRibbonControl, ByRef returnedVal)
    Call EnsureInitialized
    ' An imageMso name: Office draws its built-in icon.
    returnedVal = RibbonState_HomeUpdateImage()
End Sub

' The button's text and icon, apart from the callbacks so the live test can
' read them without the poll every callback runs.
Public Function RibbonState_HomeUpdateLabel() As String
    ' Short on purpose: a longer label widens the Home-tab group.
    If Update_IsNewerVersionKnown() Then
        RibbonState_HomeUpdateLabel = "New v" & Update_GetKnownLatestVersion()
    Else
        RibbonState_HomeUpdateLabel = "Check Updates"
    End If
End Function

Public Function RibbonState_HomeUpdateImage() As String
    If Update_IsNewerVersionKnown() Then
        RibbonState_HomeUpdateImage = "HighImportance"
    Else
        RibbonState_HomeUpdateImage = "Info"
    End If
End Function

Public Sub GetLabel_CheckForUpdates(control As IRibbonControl, ByRef returnedVal)
    Call EnsureInitialized
    If Update_IsNewerVersionKnown() Then
        returnedVal = "Update Available (v" & Update_GetKnownLatestVersion() & ")"
    Else
        returnedVal = "Check for Updates"
    End If
End Sub

Public Sub GetPressed_AutoUpdateCheck(control As IRibbonControl, ByRef returnedVal)
    Call EnsureInitialized
    returnedVal = Update_GetAutoCheckEnabled()
End Sub

Public Sub OnAction_AutoUpdateCheck(control As IRibbonControl, pressed As Boolean)
    Call EnsureInitialized
    Call Update_SetAutoCheckEnabled(pressed)
    If pressed Then Call Update_StartBackgroundCheck
    If Not g_Ribbon Is Nothing Then g_Ribbon.InvalidateControl "tglAutoUpdateCheck"
End Sub

' Once per session: PowerPoint events that pick up the background update check.
Private Sub RibbonState_HookAppEvents()
    On Error GoTo SafeExit
    If Not m_appEvents Is Nothing Then Exit Sub
    Set m_appEvents = New Cls_AppEvents
    Set m_appEvents.App = Application
    Exit Sub
SafeExit:
    Set m_appEvents = Nothing
End Sub

Public Sub RibbonState_InvalidateUpdateBadge()
    If g_Ribbon Is Nothing Then Exit Sub
    g_Ribbon.InvalidateControl "grpHomeUpdate"
    g_Ribbon.InvalidateControl "btnHomeCheckForUpdates"
    g_Ribbon.InvalidateControl "btnTabCheckForUpdates"
    g_Ribbon.InvalidateControl "btnCheckForUpdates"
End Sub

' =======================================================
' Add Title, Page Numbers Callbacks
' =======================================================
Public Sub GetLabel_SkipFirstSlides(control As IRibbonControl, ByRef returnedVal)
    Call EnsureInitialized
    returnedVal = "Skip First N Slides: " & CStr(Settings_GetSkipFirstSlides())
End Sub

Public Sub GetPressed_SkipFirstSlides(control As IRibbonControl, ByRef returnedVal)
    Call EnsureInitialized
    Dim selectedCount As Long
    selectedCount = CLng(Right$(control.Id, 1))
    returnedVal = (Settings_GetSkipFirstSlides() = selectedCount)
End Sub

Public Sub OnAction_SkipFirstSlides(control As IRibbonControl, pressed As Boolean)
    Call EnsureInitialized
    Dim selectedCount As Long
    selectedCount = CLng(Right$(control.Id, 1))
    If SaveSkipFirstSlidesSelection(selectedCount) Then
        InvalidateSkipFirstSlidesControls
    End If
End Sub

Public Sub OnAction_SkipFirstSlidesCustom(control As IRibbonControl)
    Call BeginCommand

    Dim enteredValue As String
    Dim selectedCount As Long
    Dim maxAllowed As Long
    maxAllowed = 999
    If Presentations.Count > 0 Then
        maxAllowed = ActivePresentation.Slides.Count - 1
        If maxAllowed < 0 Then maxAllowed = 0
    End If

    enteredValue = InputBox("Enter how many slides at the beginning should remain unnumbered." & vbCrLf & _
                            "Allowed range: 0 to " & CStr(maxAllowed), _
                            "Skip First N Slides", CStr(Settings_GetSkipFirstSlides()))
    If enteredValue = "" Then Exit Sub

    If Not PL_TryParseLongInRange(enteredValue, 0, maxAllowed, selectedCount) Then
        PL_MsgBox "Enter a whole number from 0 to " & CStr(maxAllowed) & ".", _
                  vbExclamation, "Skip First N Slides"
        Exit Sub
    End If

    Call Settings_SaveSkipFirstSlides(selectedCount)
    InvalidateSkipFirstSlidesControls
End Sub

Private Function SaveSkipFirstSlidesSelection(ByVal selectedCount As Long) As Boolean
    If Presentations.Count > 0 Then
        If selectedCount >= ActivePresentation.Slides.Count Then
            PL_MsgBox "The skip count must be smaller than the number of slides in the presentation.", _
                      vbExclamation, "Skip First N Slides"
            Exit Function
        End If
    End If

    Call Settings_SaveSkipFirstSlides(selectedCount)
    SaveSkipFirstSlidesSelection = True
End Function

Private Sub InvalidateSkipFirstSlidesControls()
    If g_Ribbon Is Nothing Then Exit Sub

    Dim controlIds As Variant
    Dim controlId As Variant
    controlIds = Array("mnuSkipFirstSlides", "tglSkipFirst0", "tglSkipFirst1", "tglSkipFirst2", _
                       "tglSkipFirst3", "tglSkipFirst4", "tglSkipFirst5")
    For Each controlId In controlIds
        g_Ribbon.InvalidateControl CStr(controlId)
    Next controlId
End Sub

' =======================================================
' Title Size (PL Tools tab > Add Title > Title Size)
' =======================================================

Public Sub GetLabel_TitleSize(control As IRibbonControl, ByRef returnedVal)
    Call EnsureInitialized
    returnedVal = "Title Size: " & CStr(Settings_GetTitleFontSize()) & " pt"
End Sub

Public Sub GetPressed_TitleSize(control As IRibbonControl, ByRef returnedVal)
    Call EnsureInitialized
    returnedVal = (CStr(Settings_GetTitleFontSize()) = Mid$(control.Id, Len(cTITLE_SIZE_PREFIX) + 1))
End Sub

Public Sub OnAction_TitleSize(control As IRibbonControl, pressed As Boolean)
    Call EnsureInitialized
    Call Settings_SaveTitleFontSize(Mid$(control.Id, Len(cTITLE_SIZE_PREFIX) + 1))
    Call InvalidateTitleSizeControls
End Sub

Public Sub OnAction_TitleSizeCustom(control As IRibbonControl)
    Call BeginCommand

    Dim enteredValue As String
    enteredValue = InputBox("Enter the title font size in points (8 to 48).", "Title Size", _
                            CStr(Settings_GetTitleFontSize()))
    If Trim$(enteredValue) = "" Then Exit Sub

    If Not Settings_SaveTitleFontSize(enteredValue) Then
        PL_MsgBox "Title Size must be a number between 8 and 48 points.", vbExclamation, "Title Size"
        Exit Sub
    End If
    Call InvalidateTitleSizeControls
End Sub

Private Sub InvalidateTitleSizeControls()
    If g_Ribbon Is Nothing Then Exit Sub

    Dim controlIds As Variant
    Dim controlId As Variant
    controlIds = Array("mnuTitleSize", "tglTitleSize14", "tglTitleSize16", "tglTitleSize18", _
                       "tglTitleSize20", "tglTitleSize24")
    For Each controlId In controlIds
        g_Ribbon.InvalidateControl CStr(controlId)
    Next controlId
End Sub

' =======================================================
' Title Color (Add Title) and Highlight Color (Table Settings)
' =======================================================
' Title Color is the stored DividerColor (title text and divider line);
' Highlight Color is the stored RedHighlightColor. Registry keys are unchanged.

Public Sub GetLabel_TitleColor(control As IRibbonControl, ByRef returnedVal)
    Call EnsureInitialized
    returnedVal = "Title Color: " & ColorDisplayName(Settings_GetDividerColor())
End Sub

Public Sub GetPressed_TitleColor(control As IRibbonControl, ByRef returnedVal)
    Call EnsureInitialized
    returnedVal = (StrComp("#" & Mid$(control.Id, Len(cTITLE_COLOR_PREFIX) + 1), Settings_GetDividerColor(), vbTextCompare) = 0)
End Sub

Public Sub OnAction_TitleColor(control As IRibbonControl, pressed As Boolean)
    Call EnsureInitialized
    Call Settings_SaveDividerColor("#" & Mid$(control.Id, Len(cTITLE_COLOR_PREFIX) + 1))
    Call InvalidateColorControls
End Sub

Public Sub OnAction_TitleColorCustom(control As IRibbonControl)
    Call BeginCommand
    Dim picked As Long
    If Not PL_PickColor(Settings_GetDividerColorRGB(), picked) Then Exit Sub
    Call Settings_SaveDividerColor(Settings_RGBToHex(picked))
    Call InvalidateColorControls
End Sub

Public Sub GetLabel_HighlightColor(control As IRibbonControl, ByRef returnedVal)
    Call EnsureInitialized
    returnedVal = "Highlight Color: " & ColorDisplayName(Settings_GetRedHighlightColor())
End Sub

Public Sub GetPressed_HighlightColor(control As IRibbonControl, ByRef returnedVal)
    Call EnsureInitialized
    returnedVal = (StrComp("#" & Mid$(control.Id, Len(cHIGHLIGHT_COLOR_PREFIX) + 1), Settings_GetRedHighlightColor(), vbTextCompare) = 0)
End Sub

Public Sub OnAction_HighlightColor(control As IRibbonControl, pressed As Boolean)
    Call EnsureInitialized
    Call Settings_SaveRedHighlightColor("#" & Mid$(control.Id, Len(cHIGHLIGHT_COLOR_PREFIX) + 1))
    Call InvalidateColorControls
End Sub

Public Sub OnAction_HighlightColorCustom(control As IRibbonControl)
    Call BeginCommand
    Dim picked As Long
    If Not PL_PickColor(Settings_GetRedHighlightColorRGB(), picked) Then Exit Sub
    Call Settings_SaveRedHighlightColor(Settings_RGBToHex(picked))
    Call InvalidateColorControls
End Sub

Public Sub GetLabel_StampColor(control As IRibbonControl, ByRef returnedVal)
    Call EnsureInitialized
    returnedVal = "Stamp Color: " & ColorDisplayName(Settings_GetStampColor())
End Sub

Public Sub GetPressed_StampColor(control As IRibbonControl, ByRef returnedVal)
    Call EnsureInitialized
    returnedVal = (StrComp("#" & Mid$(control.Id, Len(cSTAMP_COLOR_PREFIX) + 1), Settings_GetStampColor(), vbTextCompare) = 0)
End Sub

Public Sub OnAction_StampColor(control As IRibbonControl, pressed As Boolean)
    Call EnsureInitialized
    Call Settings_SaveStampColor("#" & Mid$(control.Id, Len(cSTAMP_COLOR_PREFIX) + 1))
    Call InvalidateColorControls
End Sub

Public Sub OnAction_StampColorCustom(control As IRibbonControl)
    Call BeginCommand
    Dim picked As Long
    If Not PL_PickColor(Settings_GetStampColorRGB(), picked) Then Exit Sub
    Call Settings_SaveStampColor(Settings_RGBToHex(picked))
    Call InvalidateColorControls
End Sub

' =======================================================
' Stamp text (Add Title > Stamp Settings)
' =======================================================
Public Sub GetLabel_StampText(control As IRibbonControl, ByRef returnedVal)
    Call EnsureInitialized
    Dim t As String
    t = g_sSecurityStamp
    If Len(t) > 30 Then t = Left$(t, 27) & "..."
    returnedVal = "Stamp Text: " & MenuLabelText(t)
End Sub

Public Sub OnAction_StampText(control As IRibbonControl)
    Call BeginCommand
    Dim entered As String
    entered = InputBox("Text that Add Stamp places at the top center of every slide." & vbCrLf & _
                       "Leave it empty to go back to the default.", "Stamp Text", g_sSecurityStamp)
    If StrPtr(entered) = 0 Then Exit Sub ' Cancel
    Call Settings_SaveSecurityStampText(entered)
    Call LoadSettingsGlobals
    If Not g_Ribbon Is Nothing Then g_Ribbon.InvalidateControl "btnStampText"
End Sub

' =======================================================
' Fonts (Apply Font > Font Settings)
' =======================================================
' dmAsianFont / dmEnglishFont list the current font, the fonts used in the
' active presentation and a few common ones; tglFontA_n / tglFontE_n carry the
' font name in their tag.
Public Sub GetLabel_FontMenu(control As IRibbonControl, ByRef returnedVal)
    Call EnsureInitialized
    If control.Id = "dmAsianFont" Then
        returnedVal = "Asian Font: " & MenuLabelText(g_sKoreanFont)
    Else
        returnedVal = "English Font: " & MenuLabelText(g_sEnglishFont)
    End If
End Sub

Public Sub GetContent_FontMenu(control As IRibbonControl, ByRef returnedVal)
    Call EnsureInitialized
    returnedVal = BuildFontMenuXml(control.Id = "dmAsianFont")
End Sub

Public Sub GetPressed_FontChoice(control As IRibbonControl, ByRef returnedVal)
    Call EnsureInitialized
    returnedVal = (StrComp(control.Tag, CurrentFontFor(Mid$(control.Id, 8, 1) = "A"), vbTextCompare) = 0)
End Sub

Public Sub OnAction_FontChoice(control As IRibbonControl, pressed As Boolean)
    Call EnsureInitialized
    Call SaveFontFor(Mid$(control.Id, 8, 1) = "A", control.Tag)
End Sub

Public Sub OnAction_FontOther(control As IRibbonControl)
    Call BeginCommand
    Dim isAsian As Boolean
    isAsian = (control.Id = "btnFontAOther")
    Dim entered As String
    entered = InputBox("Font name exactly as PowerPoint's Font box shows it.", _
                       IIf(isAsian, "Asian Font", "English Font"), CurrentFontFor(isAsian))
    If StrPtr(entered) = 0 Or Trim$(entered) = "" Then Exit Sub
    Call SaveFontFor(isAsian, entered)
End Sub

' Takes the Asian and English fonts of the selected text (or of the first
' selected shape's text), so a font is picked in PowerPoint's own Font box.
Public Sub OnAction_FontsFromSelection(control As IRibbonControl)
    Call BeginCommand

    Dim tr As TextRange
    Set tr = SelectedSampleText()
    If tr Is Nothing Then
        PL_MsgBox "Select text (or a text box) formatted with the fonts you want, then try again.", _
                  vbExclamation, "Font Settings"
        Exit Sub
    End If

    Dim asianFont As String
    Dim englishFont As String
    On Error Resume Next
    asianFont = Trim$(tr.Font.NameFarEast)
    englishFont = Trim$(tr.Font.Name)
    On Error GoTo 0
    ' Theme placeholders (+mn-lt, +mj-ea, ...) stand for the slide theme's
    ' fonts; use the font they resolve to.
    asianFont = ResolveThemeFontName(asianFont)
    englishFont = ResolveThemeFontName(englishFont)
    If asianFont = "" And englishFont = "" Then
        PL_MsgBox "The selected text has no single font to take. Select text in one font and try again.", _
                  vbExclamation, "Font Settings"
        Exit Sub
    End If

    Dim msg As String
    msg = "Use these fonts for Apply Font?" & vbCrLf & vbCrLf & _
          "  - Asian Font: " & IIf(asianFont = "", "(keep " & g_sKoreanFont & ")", asianFont) & vbCrLf & _
          "  - English Font: " & IIf(englishFont = "", "(keep " & g_sEnglishFont & ")", englishFont)
    If PL_MsgBox(msg, vbQuestion + vbYesNo, "Font Settings") <> vbYes Then Exit Sub

    If asianFont <> "" Then Call Settings_SaveKoreanFont(asianFont)
    If englishFont <> "" Then Call Settings_SaveEnglishFont(englishFont)
    Call LoadSettingsGlobals
    Call InvalidateFontControls
End Sub

' "+mn-ea" -> the theme's minor East Asian font, "+mj-lt" -> major Latin, and so
' on, from the slide being viewed. Returns "" when it cannot be resolved; any
' other name is returned as is.
Private Function ResolveThemeFontName(ByVal fontName As String) As String
    If Left$(fontName, 1) <> "+" Then
        ResolveThemeFontName = fontName
        Exit Function
    End If
    On Error GoTo SafeExit
    Dim scheme As Object
    Set scheme = ActiveWindow.View.Slide.Design.SlideMaster.Theme.ThemeFontScheme
    Dim themeFont As Object
    Select Case LCase$(fontName)
        Case "+mn-lt": Set themeFont = scheme.MinorFont(1)   ' msoThemeLatin
        Case "+mj-lt": Set themeFont = scheme.MajorFont(1)
        Case "+mn-ea": Set themeFont = scheme.MinorFont(3)   ' msoThemeEastAsian
        Case "+mj-ea": Set themeFont = scheme.MajorFont(3)
    End Select
    If Not themeFont Is Nothing Then ResolveThemeFontName = Trim$(themeFont.Name)
SafeExit:
End Function

' First character of the selected text, or of the first selected shape (or
' table cell) that has text; Nothing when there is none.
Private Function SelectedSampleText() As TextRange
    On Error GoTo SafeExit
    Dim sel As Selection
    Set sel = ActiveWindow.Selection
    Dim tr As TextRange

    If sel.Type = ppSelectionText Then
        Set tr = sel.TextRange
    ElseIf sel.Type = ppSelectionShapes Then
        Dim shp As Shape
        Set shp = sel.ShapeRange(1)
        If shp.HasTable Then
            Set tr = FirstSelectedCell(shp.Table).Shape.TextFrame.TextRange
        ElseIf shp.HasTextFrame Then
            Set tr = shp.TextFrame.TextRange
        End If
    End If
    If tr Is Nothing Then Exit Function
    If Len(Trim$(tr.Text)) = 0 Then Exit Function

    Dim i As Long
    For i = 1 To tr.Length
        If Trim$(tr.Characters(i, 1).Text) <> "" Then
            Set SelectedSampleText = tr.Characters(i, 1)
            Exit Function
        End If
    Next i
SafeExit:
End Function

' The top left one of the selected cells; the table's first cell when none is.
Private Function FirstSelectedCell(ByVal tbl As Table) As Cell
    Dim r As Long
    Dim c As Long
    For r = 1 To tbl.Rows.Count
        For c = 1 To tbl.Columns.Count
            If tbl.Cell(r, c).Selected Then
                Set FirstSelectedCell = tbl.Cell(r, c)
                Exit Function
            End If
        Next c
    Next r
    Set FirstSelectedCell = tbl.Cell(1, 1)
End Function

Private Function CurrentFontFor(ByVal isAsian As Boolean) As String
    If isAsian Then
        CurrentFontFor = g_sKoreanFont
    Else
        CurrentFontFor = g_sEnglishFont
    End If
End Function

Private Sub SaveFontFor(ByVal isAsian As Boolean, ByVal fontName As String)
    If isAsian Then
        Call Settings_SaveKoreanFont(fontName)
    Else
        Call Settings_SaveEnglishFont(fontName)
    End If
    Call LoadSettingsGlobals
    Call InvalidateFontControls
End Sub

Private Function BuildFontMenuXml(ByVal isAsian As Boolean) As String
    Dim names As Object
    Set names = CreateObject("Scripting.Dictionary")
    names.CompareMode = vbTextCompare

    Call AddFontName(names, CurrentFontFor(isAsian))

    ' Fonts used in the presentation being edited.
    On Error Resume Next
    Dim f As Object
    If Presentations.Count > 0 Then
        For Each f In ActivePresentation.Fonts
            Call AddFontName(names, CStr(f.Name))
        Next f
    End If
    On Error GoTo 0

    Dim presets As Variant
    Dim p As Variant
    If isAsian Then
        presets = Array("Malgun Gothic")
    Else
        presets = Array("Arial", "Arial Narrow", "Calibri", "Segoe UI")
    End If
    For Each p In presets
        Call AddFontName(names, CStr(p))
    Next p

    Dim kind As String
    kind = IIf(isAsian, "A", "E")
    Dim s As String
    s = "<menu xmlns=""" & cRIBBON_NS & """>"
    Dim i As Long
    Dim k As Variant
    For Each k In names.Keys
        i = i + 1
        s = s & "<toggleButton id=""tglFont" & kind & "_" & CStr(i) & """" & _
                " label=""" & PL_XmlAttrEncode(Replace(CStr(k), "&", "&&")) & """" & _
                " tag=""" & PL_XmlAttrEncode(CStr(k)) & """" & _
                " getPressed=""GetPressed_FontChoice"" onAction=""OnAction_FontChoice""/>"
    Next k
    s = s & "<menuSeparator id=""sepFont" & kind & "Other""/>" & _
            "<button id=""btnFont" & kind & "Other"" label=""Other Font..."" onAction=""OnAction_FontOther""/>" & _
            "</menu>"
    BuildFontMenuXml = s
End Function

Private Sub AddFontName(ByVal names As Object, ByVal fontName As String)
    fontName = Trim$(fontName)
    If fontName = "" Or Left$(fontName, 1) = "+" Then Exit Sub
    ' Real font names are short and printable; anything else (a damaged
    ' registry value, say) would only risk the whole menu failing to open.
    If Len(fontName) > 64 Then Exit Sub
    Dim i As Long
    For i = 1 To Len(fontName)
        If AscW(Mid$(fontName, i, 1)) < 32 And AscW(Mid$(fontName, i, 1)) >= 0 Then Exit Sub
    Next i
    If names.Count >= cMAX_FONT_MENU_ITEMS Then Exit Sub
    If Not names.Exists(fontName) Then names.Add fontName, True
End Sub

Private Sub InvalidateFontControls()
    If g_Ribbon Is Nothing Then Exit Sub
    g_Ribbon.InvalidateControl "dmAsianFont"
    g_Ribbon.InvalidateControl "dmEnglishFont"
    g_Ribbon.InvalidateControl "btnApplyFont"
    g_Ribbon.InvalidateControl "btnApplyFontCurrentSlide"
    g_Ribbon.InvalidateControl "btnApplyFontMain"
    g_Ribbon.InvalidateControl "btnApplyFontMasters"
End Sub

' A single & in a menu label is a mnemonic; show it literally.
Private Function MenuLabelText(ByVal s As String) As String
    MenuLabelText = Replace(s, "&", "&&")
End Function

' Preset name for the menu label, or the hex code for any other color.
Private Function ColorDisplayName(ByVal hexColor As String) As String
    Select Case UCase$(hexColor)
        Case "#000000": ColorDisplayName = "Black"
        Case "#808080": ColorDisplayName = "Gray"
        Case "#FFFFFF": ColorDisplayName = "White"
        Case "#404040": ColorDisplayName = "Dark Gray"
        Case "#002060": ColorDisplayName = "Navy"
        Case "#0070C0": ColorDisplayName = "Blue"
        Case "#DC3232": ColorDisplayName = "Red"
        Case "#C00000": ColorDisplayName = "Dark Red"
        Case "#FF0000": ColorDisplayName = "Bright Red"
        Case Else: ColorDisplayName = UCase$(hexColor)
    End Select
End Function

Private Sub InvalidateColorControls()
    If g_Ribbon Is Nothing Then Exit Sub

    Dim controlIds As Variant
    Dim controlId As Variant
    controlIds = Array("mnuTitleColor", "tglTitleColor_000000", "tglTitleColor_404040", _
                       "tglTitleColor_002060", "tglTitleColor_0070C0", _
                       "mnuHighlightColor", "tglHighlightColor_DC3232", _
                       "tglHighlightColor_C00000", "tglHighlightColor_FF0000", _
                       "mnuStampColor", "tglStampColor_808080", "tglStampColor_000000", _
                       "tglStampColor_DC3232", "tglStampColor_002060")
    For Each controlId In controlIds
        g_Ribbon.InvalidateControl CStr(controlId)
    Next controlId
End Sub

' =======================================================
' Divider position and weight (Add Title), page number format (Page Numbers)
' =======================================================
Public Sub GetLabel_DividerTop(control As IRibbonControl, ByRef returnedVal)
    Call EnsureInitialized
    returnedVal = "Divider Position: " & CStr(Settings_GetDividerTop()) & " pt"
End Sub

Public Sub GetPressed_DividerTop(control As IRibbonControl, ByRef returnedVal)
    Call EnsureInitialized
    returnedVal = (Abs(Settings_GetDividerTop() - CSng(Val(Mid$(control.Id, Len(cDIVIDER_TOP_PREFIX) + 1)))) < 0.01!)
End Sub

Public Sub OnAction_DividerTop(control As IRibbonControl, pressed As Boolean)
    Call EnsureInitialized
    Call Settings_SaveDividerTop(Mid$(control.Id, Len(cDIVIDER_TOP_PREFIX) + 1))
    Call InvalidateDividerControls
End Sub

Public Sub OnAction_DividerTopCustom(control As IRibbonControl)
    Call BeginCommand
    Dim enteredValue As String
    enteredValue = InputBox("Enter the divider position from the top of the slide in points (30 to 150).", _
                            "Divider Position", CStr(Settings_GetDividerTop()))
    If Trim$(enteredValue) = "" Then Exit Sub
    If Not Settings_SaveDividerTop(enteredValue) Then
        PL_MsgBox "Divider Position must be a number between 30 and 150 points.", vbExclamation, "Divider Position"
        Exit Sub
    End If
    Call InvalidateDividerControls
End Sub

Public Sub GetLabel_DividerWeight(control As IRibbonControl, ByRef returnedVal)
    Call EnsureInitialized
    returnedVal = "Divider Weight: " & CStr(Settings_GetDividerWeight()) & " pt"
End Sub

Public Sub GetPressed_DividerWeight(control As IRibbonControl, ByRef returnedVal)
    Call EnsureInitialized
    returnedVal = (Abs(Settings_GetDividerWeight() - DividerWeightFromId(control.Id)) < 0.00001!)
End Sub

Public Sub OnAction_DividerWeight(control As IRibbonControl, pressed As Boolean)
    Call EnsureInitialized
    Call Settings_SaveDividerWeight(CStr(DividerWeightFromId(control.Id)))
    Call InvalidateDividerControls
End Sub

Public Sub OnAction_DividerWeightCustom(control As IRibbonControl)
    Call BeginCommand
    Dim enteredValue As String
    enteredValue = InputBox("Enter the divider thickness in points (0.1 to 6).", _
                            "Divider Weight", CStr(Settings_GetDividerWeight()))
    If Trim$(enteredValue) = "" Then Exit Sub
    If Not Settings_SaveDividerWeight(enteredValue) Then
        PL_MsgBox "Divider Weight must be a number between 0.1 and 6 points.", vbExclamation, "Divider Weight"
        Exit Sub
    End If
    Call InvalidateDividerControls
End Sub

' tglDividerWeight075 -> 0.75
Private Function DividerWeightFromId(ByVal controlId As String) As Single
    DividerWeightFromId = CSng(Val(Mid$(controlId, Len(cDIVIDER_WEIGHT_PREFIX) + 1))) / 100!
End Function

Private Sub InvalidateDividerControls()
    If g_Ribbon Is Nothing Then Exit Sub

    Dim controlIds As Variant
    Dim controlId As Variant
    controlIds = Array("mnuDividerTop", "tglDividerTop36", "tglDividerTop45", "tglDividerTop54", "tglDividerTop72", _
                       "mnuDividerWeight", "tglDividerWeight025", "tglDividerWeight050", "tglDividerWeight075", _
                       "tglDividerWeight100", "tglDividerWeight150")
    For Each controlId In controlIds
        g_Ribbon.InvalidateControl CStr(controlId)
    Next controlId
End Sub

Public Sub GetLabel_PageNumberFormat(control As IRibbonControl, ByRef returnedVal)
    Call EnsureInitialized
    Select Case Settings_GetPageNumberFormat()
        Case 2: returnedVal = "Format: - 3 -"
        Case 3: returnedVal = "Format: Page 3 of 12"
        Case 4: returnedVal = "Format: 3"
        Case Else: returnedVal = "Format: 3 / 12"
    End Select
End Sub

Public Sub GetPressed_PageNumberFormat(control As IRibbonControl, ByRef returnedVal)
    Call EnsureInitialized
    returnedVal = (CStr(Settings_GetPageNumberFormat()) = Mid$(control.Id, Len(cPAGE_FORMAT_PREFIX) + 1))
End Sub

Public Sub OnAction_PageNumberFormat(control As IRibbonControl, pressed As Boolean)
    Call EnsureInitialized
    Call Settings_SavePageNumberFormat(CLng(Val(Mid$(control.Id, Len(cPAGE_FORMAT_PREFIX) + 1))))
    Call InvalidatePageNumberFormatControls
End Sub

Private Sub InvalidatePageNumberFormatControls()
    If g_Ribbon Is Nothing Then Exit Sub

    Dim controlIds As Variant
    Dim controlId As Variant
    controlIds = Array("mnuPageNumberFormat", "tglPageFormat1", "tglPageFormat2", "tglPageFormat3", "tglPageFormat4")
    For Each controlId In controlIds
        g_Ribbon.InvalidateControl CStr(controlId)
    Next controlId
End Sub

' =======================================================
' Manual group (Add Badge, Renumber Badges, Notes Box, Highlight Box, Badge Settings)
' =======================================================
Public Sub OnAction_AddNumberBadge(control As IRibbonControl)
    Call BeginCommand
    Call AddNumberBadge
End Sub

Public Sub OnAction_RenumberBadges(control As IRibbonControl)
    Call BeginCommand
    Call RenumberBadges
End Sub

Public Sub OnAction_AddNotesBox(control As IRibbonControl)
    Call BeginCommand
    Call AddNotesBox
End Sub

Public Sub OnAction_AddHighlightBox(control As IRibbonControl)
    Call BeginCommand
    Call AddHighlightBox
End Sub

Public Sub GetLabel_BadgeFill(control As IRibbonControl, ByRef returnedVal)
    Call EnsureInitialized
    returnedVal = "Color: " & ColorDisplayName(Settings_GetBadgeFillColor())
End Sub

Public Sub GetPressed_BadgeFill(control As IRibbonControl, ByRef returnedVal)
    Call EnsureInitialized
    returnedVal = (StrComp("#" & Mid$(control.Id, Len(cBADGE_FILL_PREFIX) + 1), Settings_GetBadgeFillColor(), vbTextCompare) = 0)
End Sub

Public Sub OnAction_BadgeFill(control As IRibbonControl, pressed As Boolean)
    Call EnsureInitialized
    Call Settings_SaveBadgeFillColor("#" & Mid$(control.Id, Len(cBADGE_FILL_PREFIX) + 1))
    Call InvalidateBadgeControls
End Sub

Public Sub OnAction_BadgeFillCustom(control As IRibbonControl)
    Call BeginCommand
    Dim picked As Long
    If Not PL_PickColor(Settings_HexToRGB(Settings_GetBadgeFillColor()), picked) Then Exit Sub
    Call Settings_SaveBadgeFillColor(Settings_RGBToHex(picked))
    Call InvalidateBadgeControls
End Sub

Public Sub GetLabel_BadgeStyle(control As IRibbonControl, ByRef returnedVal)
    Call EnsureInitialized
    Select Case Settings_GetBadgeStyle()
        Case "upper": returnedVal = "Style: A, B, C"
        Case "lower": returnedVal = "Style: a, b, c"
        Case Else: returnedVal = "Style: 1, 2, 3"
    End Select
End Sub

Public Sub GetPressed_BadgeStyle(control As IRibbonControl, ByRef returnedVal)
    Call EnsureInitialized
    returnedVal = (Mid$(control.Id, Len(cBADGE_STYLE_PREFIX) + 1) = Settings_GetBadgeStyle())
End Sub

' A new style starts again at 1, A or a (unless a badge is selected).
Public Sub OnAction_BadgeStyle(control As IRibbonControl, pressed As Boolean)
    Call EnsureInitialized
    Dim styleName As String
    styleName = Mid$(control.Id, Len(cBADGE_STYLE_PREFIX) + 1)
    If styleName <> Settings_GetBadgeStyle() Then
        If Settings_SaveBadgeStyle(styleName) Then Call Badge_RestartSequence
    End If
    Call InvalidateBadgeControls
End Sub

Public Sub GetLabel_BadgeSize(control As IRibbonControl, ByRef returnedVal)
    Call EnsureInitialized
    returnedVal = "Size: " & CStr(Settings_GetBadgeSize()) & " in"
End Sub

Public Sub GetPressed_BadgeSize(control As IRibbonControl, ByRef returnedVal)
    Call EnsureInitialized
    returnedVal = (Abs(Settings_GetBadgeSize() - BadgeSizeFromId(control.Id)) < 0.0001!)
End Sub

Public Sub OnAction_BadgeSize(control As IRibbonControl, pressed As Boolean)
    Call EnsureInitialized
    Call Settings_SaveBadgeSize(CStr(BadgeSizeFromId(control.Id)))
    Call InvalidateBadgeControls
End Sub

' tglBadgeSize025 -> 0.25
Private Function BadgeSizeFromId(ByVal controlId As String) As Single
    BadgeSizeFromId = CSng(Val(Mid$(controlId, Len(cBADGE_SIZE_PREFIX) + 1))) / 100!
End Function

Private Sub InvalidateBadgeControls()
    If g_Ribbon Is Nothing Then Exit Sub

    Dim controlIds As Variant
    Dim controlId As Variant
    controlIds = Array("mnuBadgeFill", "tglBadgeFill_C00000", "tglBadgeFill_404040", "tglBadgeFill_000000", _
                       "mnuBadgeSize", "tglBadgeSize020", "tglBadgeSize025", "tglBadgeSize030", _
                       "mnuBadgeStyle", "tglBadgeStyle_number", "tglBadgeStyle_upper", "tglBadgeStyle_lower")
    For Each controlId In controlIds
        g_Ribbon.InvalidateControl CStr(controlId)
    Next controlId
End Sub

' =======================================================
' Table group (Table Lines, Table Settings; Highlight is under Font above)
' =======================================================
Public Sub OnAction_TableLines(control As IRibbonControl)
    Call BeginCommand
    Call FormatTableLines
End Sub

Public Sub GetLabel_TableColor(control As IRibbonControl, ByRef returnedVal)
    Call EnsureInitialized
    returnedVal = "Line Color: " & ColorDisplayName(Settings_GetTableLineColor())
End Sub

Public Sub GetPressed_TableColor(control As IRibbonControl, ByRef returnedVal)
    Call EnsureInitialized
    returnedVal = (StrComp("#" & Mid$(control.Id, Len(cTABLE_COLOR_PREFIX) + 1), Settings_GetTableLineColor(), vbTextCompare) = 0)
End Sub

Public Sub OnAction_TableColor(control As IRibbonControl, pressed As Boolean)
    Call EnsureInitialized
    Call Settings_SaveTableLineColor("#" & Mid$(control.Id, Len(cTABLE_COLOR_PREFIX) + 1))
    Call InvalidateTableControls
End Sub

Public Sub OnAction_TableColorCustom(control As IRibbonControl)
    Call BeginCommand
    Dim picked As Long
    If Not PL_PickColor(Settings_HexToRGB(Settings_GetTableLineColor()), picked) Then Exit Sub
    Call Settings_SaveTableLineColor(Settings_RGBToHex(picked))
    Call InvalidateTableControls
End Sub

Public Sub GetLabel_TableWeight(control As IRibbonControl, ByRef returnedVal)
    Call EnsureInitialized
    returnedVal = "Line Weight: " & CStr(Settings_GetTableLineWeight()) & " pt"
End Sub

Public Sub GetPressed_TableWeight(control As IRibbonControl, ByRef returnedVal)
    Call EnsureInitialized
    returnedVal = (Abs(Settings_GetTableLineWeight() - TableWeightFromId(control.Id)) < 0.0001!)
End Sub

Public Sub OnAction_TableWeight(control As IRibbonControl, pressed As Boolean)
    Call EnsureInitialized
    Call Settings_SaveTableLineWeight(CStr(TableWeightFromId(control.Id)))
    Call InvalidateTableControls
End Sub

Public Sub OnAction_TableWeightCustom(control As IRibbonControl)
    Call BeginCommand
    Dim enteredValue As String
    enteredValue = InputBox("Enter the table line thickness in points (0.25 to 6).", _
                            "Line Weight", CStr(Settings_GetTableLineWeight()))
    If Trim$(enteredValue) = "" Then Exit Sub
    If Not Settings_SaveTableLineWeight(enteredValue) Then
        PL_MsgBox "Line Weight must be a number between 0.25 and 6 points.", vbExclamation, "Line Weight"
        Exit Sub
    End If
    Call InvalidateTableControls
End Sub

' tglTableWeight075 -> 0.75
Private Function TableWeightFromId(ByVal controlId As String) As Single
    TableWeightFromId = CSng(Val(Mid$(controlId, Len(cTABLE_WEIGHT_PREFIX) + 1))) / 100!
End Function

Private Sub InvalidateTableControls()
    If g_Ribbon Is Nothing Then Exit Sub

    Dim controlIds As Variant
    Dim controlId As Variant
    controlIds = Array("mnuTableColor", "tglTableColor_808080", "tglTableColor_404040", "tglTableColor_000000", "tglTableColor_002060", _
                       "mnuTableWeight", "tglTableWeight050", "tglTableWeight075", "tglTableWeight100", _
                       "tglTableWeight150", "tglTableWeight225")
    For Each controlId In controlIds
        g_Ribbon.InvalidateControl CStr(controlId)
    Next controlId
End Sub

' Adjust group; the align and distribute buttons are PowerPoint's own.
Public Sub OnAction_Adjust(control As IRibbonControl)
    Call BeginCommand
    Select Case control.Id
        Case "btnLinesCloser"
            Call ChangeLineSpacing(-1)
        Case "btnLinesWider"
            Call ChangeLineSpacing(1)
        Case "btnMergeTextMain", "btnMergeText"
            Call MergeTextBoxes(False)
        Case "btnMergeTextOneFormat"
            Call MergeTextBoxes(True)
        Case "btnSplitText"
            Call SplitTextBoxes
    End Select
End Sub

Public Sub OnAction_Template(control As IRibbonControl)
    Call BeginCommand
    Select Case control.Id
        Case "btnAddTitleMain", "btnAddSlideTitle"
            Call AddSlideTitleLine
        Case "btnStampSecurity"
            Call ApplySecurityLabel
        Case "btnClearSecurityStamp"
            Call ClearSecurityLabel
        Case "btnPageNumbersMain", "btnPageNumbersWhole"
            Call ApplySectionPageNumbers(0)
        Case "btnPageNumbersSection"
            Call ApplySectionPageNumbers(1)
        Case "btnClearFooterNumbers"
            Call ClearFooterNumberTextBoxes
        Case "btnClearBelowTitle"
            Call ClearBelowTitleLine
    End Select
End Sub
