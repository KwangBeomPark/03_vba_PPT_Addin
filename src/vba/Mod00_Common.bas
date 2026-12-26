Attribute VB_Name = "Mod00_Common"
Option Explicit

'====================================================================
' [Common] Shared helpers used across PL Tools modules
'====================================================================

' Module-level declarations must stay above every procedure; VBA rejects
' declarations placed after an End Sub/End Function with a compile error.
' Bounds for the SlideWidth notes/settings value.
Public Const PL_MIN_SLIDE_WIDTH As Long = 320
Public Const PL_MAX_SLIDE_WIDTH As Long = 4096
' Upper bound for a single slide number in the "which slides to send" input.
Private Const cMAX_SLIDE_NUMBER_INPUT As Long = 100000

' Mouse position in screen pixels, for PL_GetCursorScreenPos.
Private Type PL_POINT
    x As Long
    y As Long
End Type

' Win32 declarations for PL_FreezeRedraw (must also stay above every procedure).
#If VBA7 Then
Private Declare PtrSafe Function FindWindowA Lib "user32" (ByVal lpClassName As String, ByVal lpWindowName As String) As LongPtr
Private Declare PtrSafe Function SendMessageA Lib "user32" (ByVal hWnd As LongPtr, ByVal wMsg As Long, ByVal wParam As LongPtr, ByVal lParam As LongPtr) As LongPtr
Private Declare PtrSafe Function RedrawWindow Lib "user32" (ByVal hWnd As LongPtr, ByVal lprcUpdate As LongPtr, ByVal hrgnUpdate As LongPtr, ByVal flags As Long) As Long
Private Declare PtrSafe Function MessageBoxW Lib "user32" (ByVal hWnd As LongPtr, ByVal lpText As LongPtr, ByVal lpCaption As LongPtr, ByVal uType As Long) As Long
Private Declare PtrSafe Function GetActiveWindow Lib "user32" () As LongPtr
Private Declare PtrSafe Function GetAsyncKeyState Lib "user32" (ByVal vKey As Long) As Integer
Private Declare PtrSafe Function GetCursorPos Lib "user32" (ByRef lpPoint As PL_POINT) As Long
Private Declare PtrSafe Function SetThreadDpiAwarenessContext Lib "user32" (ByVal dpiContext As LongPtr) As LongPtr
Private Declare PtrSafe Function GetWindowDpiAwarenessContext Lib "user32" (ByVal hWnd As LongPtr) As LongPtr
#Else
Private Declare Function FindWindowA Lib "user32" (ByVal lpClassName As String, ByVal lpWindowName As String) As Long
Private Declare Function SendMessageA Lib "user32" (ByVal hWnd As Long, ByVal wMsg As Long, ByVal wParam As Long, ByVal lParam As Long) As Long
Private Declare Function RedrawWindow Lib "user32" (ByVal hWnd As Long, ByVal lprcUpdate As Long, ByVal hrgnUpdate As Long, ByVal flags As Long) As Long
Private Declare Function MessageBoxW Lib "user32" (ByVal hWnd As Long, ByVal lpText As Long, ByVal lpCaption As Long, ByVal uType As Long) As Long
Private Declare Function GetActiveWindow Lib "user32" () As Long
Private Declare Function GetAsyncKeyState Lib "user32" (ByVal vKey As Long) As Integer
Private Declare Function GetCursorPos Lib "user32" (ByRef lpPoint As PL_POINT) As Long
Private Declare Function SetThreadDpiAwarenessContext Lib "user32" (ByVal dpiContext As Long) As Long
Private Declare Function GetWindowDpiAwarenessContext Lib "user32" (ByVal hWnd As Long) As Long
#End If

' Windows color dialog for PL_PickColor (comdlg32 CHOOSECOLORW).
#If VBA7 Then
Private Type PL_CHOOSECOLOR
    lStructSize As Long
    hwndOwner As LongPtr
    hInstance As LongPtr
    rgbResult As Long
    lpCustColors As LongPtr
    Flags As Long
    lCustData As LongPtr
    lpfnHook As LongPtr
    lpTemplateName As LongPtr
End Type
Private Declare PtrSafe Function ChooseColorW Lib "comdlg32" (ByRef lpcc As PL_CHOOSECOLOR) As Long
Private Declare PtrSafe Function CommDlgExtendedError Lib "comdlg32" () As Long
#Else
Private Type PL_CHOOSECOLOR
    lStructSize As Long
    hwndOwner As Long
    hInstance As Long
    rgbResult As Long
    lpCustColors As Long
    Flags As Long
    lCustData As Long
    lpfnHook As Long
    lpTemplateName As Long
End Type
Private Declare Function ChooseColorW Lib "comdlg32" (ByRef lpcc As PL_CHOOSECOLOR) As Long
Private Declare Function CommDlgExtendedError Lib "comdlg32" () As Long
#End If
Private Const CC_RGBINIT As Long = &H1
Private Const CC_FULLOPEN As Long = &H2
' The dialog's 16 "custom colors" slots, kept for this PowerPoint session.
Private m_lCustomColors(0 To 15) As Long

Private Const VK_ESCAPE As Long = &H1B

Private Const WM_SETREDRAW As Long = &HB
Private Const cRDW_REFRESH As Long = &H181  ' RDW_INVALIDATE Or RDW_ALLCHILDREN Or RDW_UPDATENOW

' Longest recorded result text, marker and time included. The limit dates from
' the removed ribbon status label; the live tests still check it so results stay
' short if they are ever shown again.
Private Const cMAX_STATUS_LEN As Long = 25
' Progress updates call DoEvents; at most one per interval (seconds).
Private Const cPROGRESS_INTERVAL_SEC As Single = 0.3
Private m_sngLastProgressUpdate As Single

'====================================================================
' [Unicode-Safe Message Box]
' Displays multi-language text (Korean, Polish, English, etc.) without mojibake
' on any Windows locale / Office edition by invoking Win32 MessageBoxW directly.
'====================================================================
Public Function PL_MsgBox(ByVal Prompt As String, Optional ByVal Buttons As VbMsgBoxStyle = vbOKOnly, Optional ByVal Title As String = "PL Tools") As VbMsgBoxResult
    Dim ret As Long
    #If VBA7 Then
        Dim hWndOwner As LongPtr
    #Else
        Dim hWndOwner As Long
    #End If
    
    On Error Resume Next
    hWndOwner = GetActiveWindow()
    On Error GoTo Fallback
    
    ret = MessageBoxW(hWndOwner, StrPtr(Prompt), StrPtr(Title), Buttons)
    If ret <> 0 Then
        PL_MsgBox = ret
        Exit Function
    End If
    
Fallback:
    ' Safe fallback to native VBA MsgBox if Win32 API fails
    PL_MsgBox = MsgBox(Prompt, Buttons, Title)
End Function

' Remove the file extension from a file name (keeps everything before the last dot).
Public Function PL_StripExtension(ByVal fileName As String) As String
    Dim dotPos As Long
    dotPos = InStrRev(fileName, ".")
    If dotPos > 1 Then
        PL_StripExtension = Left$(fileName, dotPos - 1)
    Else
        PL_StripExtension = fileName
    End If
End Function

' Presentation title without extension (safe fallback for unsaved files).
Public Function PL_GetPresentationTitle(ByVal pres As Presentation) As String
    Dim s As String
    s = PL_StripExtension(pres.Name)
    If Trim$(s) = "" Then s = "Unsaved_Presentation"
    PL_GetPresentationTitle = s
End Function

' Single source of truth for the default email subject.
Public Function PL_GetDefaultSubject(ByVal pres As Presentation) As String
    PL_GetDefaultSubject = "[PL Tools] " & PL_GetPresentationTitle(pres)
End Function

' Single source of truth for the default email body.
Public Function PL_GetDefaultBody() As String
    PL_GetDefaultBody = "This email was sent via PL Tools."
End Function

' Escape the characters that would otherwise break HTML rendering.
Public Function PL_HtmlEncode(ByVal s As String) As String
    s = Replace(s, "&", "&amp;")
    s = Replace(s, "<", "&lt;")
    s = Replace(s, ">", "&gt;")
    PL_HtmlEncode = s
End Function

' Escape text for use inside a double-quoted XML attribute value. Needed by the
' dynamicMenu content callbacks, where a user-supplied profile name ends up
' inside a label attribute and a stray & or " would make Office reject the menu.
' The ampersand must be replaced first or the later escapes get double-encoded.
Public Function PL_XmlAttrEncode(ByVal s As String) As String
    s = Replace(s, "&", "&amp;")
    s = Replace(s, "<", "&lt;")
    s = Replace(s, ">", "&gt;")
    s = Replace(s, """", "&quot;")
    s = Replace(s, "'", "&apos;")
    PL_XmlAttrEncode = s
End Function

' Canonical boolean text used in the notes email block.
Public Function PL_BoolToStr(ByVal b As Boolean) As String
    If b Then
        PL_BoolToStr = "True"
    Else
        PL_BoolToStr = "False"
    End If
End Function

' Lenient boolean parser. Returns True when the text was understood.
Public Function PL_TryParseBool(ByVal s As String, ByRef result As Boolean) As Boolean
    Select Case LCase$(Trim$(s))
        Case "true", "yes", "1", "y"
            result = True
            PL_TryParseBool = True
        Case "false", "no", "0", "n"
            result = False
            PL_TryParseBool = True
        Case Else
            PL_TryParseBool = False
    End Select
End Function

' Toggle ScreenUpdating defensively. Uses a late-bound Object so the member
' is resolved at runtime; the property is absent on older PowerPoint builds,
' where an early-bound call would raise an uncatchable compile error.
Public Sub PL_SetScreenUpdating(ByVal bOn As Boolean)
    On Error Resume Next
    Dim app As Object
    Set app = Application
    app.ScreenUpdating = bOn
    On Error GoTo 0
End Sub

' Suppress main-window repaints during bulk formatting. PowerPoint otherwise
' repaints after every formatting change, which dominates the runtime on large
' tables. EVERY caller must re-enable on both its cleanup and error paths, or
' the PowerPoint window stays visually frozen until the next repaint.
Public Sub PL_FreezeRedraw(ByVal bFreeze As Boolean)
    On Error Resume Next
    #If VBA7 Then
        Dim hWndFrame As LongPtr
    #Else
        Dim hWndFrame As Long
    #End If
    hWndFrame = FindWindowA("PPTFrameClass", vbNullString)
    If hWndFrame = 0 Then Exit Sub

    If bFreeze Then
        SendMessageA hWndFrame, WM_SETREDRAW, 0, 0
    Else
        SendMessageA hWndFrame, WM_SETREDRAW, 1, 0
        RedrawWindow hWndFrame, 0, 0, cRDW_REFRESH
    End If
    On Error GoTo 0
End Sub

'====================================================================
' [Slide numbers] Shared parsing for the "which slides to send" input.
' Accepts "All", a comma list like "1,3,5", a print-style range like
' "1-5" / "1~5", or a mix such as "1,3,5-8". Used by both the ribbon
' Slides box and the Slide 1 notes email block.
'====================================================================

' Parses a whole number without raising an overflow error. The caller controls
' the allowed range so ribbon callbacks and notes parsing stay safe.
Public Function PL_TryParseLongInRange(ByVal s As String, ByVal minValue As Long, _
                                       ByVal maxValue As Long, ByRef result As Long) As Boolean
    Dim parsedValue As Long

    s = Trim$(s)
    If s = "" Then Exit Function
    If s Like "*[!0-9]*" Then Exit Function
    If Len(s) > 10 Then Exit Function

    On Error GoTo SafeExit
    parsedValue = CLng(s)
    If parsedValue < minValue Or parsedValue > maxValue Then Exit Function

    result = parsedValue
    PL_TryParseLongInRange = True

SafeExit:
End Function

' True when the text is a valid slide-number spec (does not check the
' actual slide count, only the format).
Public Function PL_IsValidSlideNumberList(ByVal s As String) As Boolean
    s = LCase$(Trim$(s))
    If s = "all" Then
        PL_IsValidSlideNumberList = True
        Exit Function
    End If
    If s = "" Then
        PL_IsValidSlideNumberList = False
        Exit Function
    End If

    Dim parts() As String
    parts = Split(s, ",")

    Dim idx As Long, part As String
    Dim dashPos As Long, leftStr As String, rightStr As String
    Dim parsedNumber As Long
    For idx = LBound(parts) To UBound(parts)
        part = Trim$(parts(idx))
        ' Accept "~" as a range separator too; normalize to "-".
        part = Replace(part, "~", "-")

        If part = "" Then
            PL_IsValidSlideNumberList = False
            Exit Function
        End If

        dashPos = InStr(part, "-")
        If dashPos > 0 Then
            leftStr = Trim$(Left$(part, dashPos - 1))
            rightStr = Trim$(Mid$(part, dashPos + 1))
            ' Both sides must be safe bounded numbers (rejects "1-5-7", "-3",
            ' extremely large values, and values that would overflow CLng).
            If Not PL_TryParseLongInRange(leftStr, 1, cMAX_SLIDE_NUMBER_INPUT, parsedNumber) _
               Or Not PL_TryParseLongInRange(rightStr, 1, cMAX_SLIDE_NUMBER_INPUT, parsedNumber) Then
                PL_IsValidSlideNumberList = False
                Exit Function
            End If
        Else
            If Not PL_TryParseLongInRange(part, 1, cMAX_SLIDE_NUMBER_INPUT, parsedNumber) Then
                PL_IsValidSlideNumberList = False
                Exit Function
            End If
        End If
    Next idx

    PL_IsValidSlideNumberList = True
End Function

' Expand a slide-number spec into a normalized, sorted, de-duplicated comma
' list within [1, totalSlides]. Ranges are expanded; reversed ranges ("5-1")
' are accepted. Returns "All" for the all-slides case, or "" when nothing
' falls inside the presentation range.
Public Function PL_ExpandSlideNumbers(ByVal s As String, ByVal totalSlides As Long) As String
    s = Trim$(s)
    If s = "" Or LCase$(s) = "all" Then
        PL_ExpandSlideNumbers = "All"
        Exit Function
    End If
    If totalSlides < 1 Then Exit Function

    Dim seen As Object
    Set seen = CreateObject("Scripting.Dictionary")

    Dim parts() As String
    parts = Split(s, ",")

    Dim idx As Long, part As String
    Dim dashPos As Long, leftStr As String, rightStr As String
    Dim a As Long, b As Long, n As Long, tmp As Long

    For idx = LBound(parts) To UBound(parts)
        part = Trim$(parts(idx))
        part = Replace(part, "~", "-")
        If part <> "" Then
            dashPos = InStr(part, "-")
            If dashPos > 0 Then
                leftStr = Trim$(Left$(part, dashPos - 1))
                rightStr = Trim$(Mid$(part, dashPos + 1))
                If PL_TryParseLongInRange(leftStr, 1, cMAX_SLIDE_NUMBER_INPUT, a) _
                   And PL_TryParseLongInRange(rightStr, 1, cMAX_SLIDE_NUMBER_INPUT, b) Then
                    If a > b Then
                        tmp = a: a = b: b = tmp
                    End If
                    If a < 1 Then a = 1
                    If b > totalSlides Then b = totalSlides
                    For n = a To b
                        seen(n) = True
                    Next n
                End If
            ElseIf PL_TryParseLongInRange(part, 1, cMAX_SLIDE_NUMBER_INPUT, n) Then
                If n >= 1 And n <= totalSlides Then seen(n) = True
            End If
        End If
    Next idx

    ' Emit in ascending slide order.
    Dim outStr As String
    For n = 1 To totalSlides
        If seen.Exists(n) Then
            If outStr = "" Then
                outStr = CStr(n)
            Else
                outStr = outStr & "," & CStr(n)
            End If
        End If
    Next n

    Set seen = Nothing
    PL_ExpandSlideNumbers = outStr
End Function

'====================================================================
' [File Name Sanitizer]
' Sanitizes a file name by replacing forbidden filesystem characters (\/:*?"<>|)
' and control characters with an underscore, while fully preserving Unicode (Korean, etc.).
'====================================================================
Public Function PL_SanitizeFileName(ByVal fileName As String) As String
    Dim badChars As Variant
    Dim ch As Variant
    Dim s As String
    Dim i As Long
    
    s = Trim$(fileName)
    If s = "" Then s = "Presentation"
    
    badChars = Array("\", "/", ":", "*", "?", """", "<", ">", "|")
    For Each ch In badChars
        s = Replace(s, CStr(ch), "_")
    Next ch
    
    ' Replace ASCII control characters (0-31)
    For i = 0 To 31
        s = Replace(s, Chr$(i), "_")
    Next i
    
    ' Trim leading/trailing dots and spaces
    s = Trim$(s)
    Do While (Left$(s, 1) = "." Or Left$(s, 1) = "_") And Len(s) > 1
        s = Mid$(s, 2)
    Loop
    Do While (Right$(s, 1) = "." Or Right$(s, 1) = "_") And Len(s) > 1
        s = Left$(s, Len(s) - 1)
    Loop
    
    If Trim$(s) = "" Or s = "." Or s = "_" Then s = "Presentation"
    
    PL_SanitizeFileName = s
End Function

'====================================================================
' [Progress & Result Feedback]
' PowerPoint has no Application.StatusBar. Progress and results are recorded as
' the last command's result text (RibbonState_SetToolStatus) for the live
' tests; nothing is shown on the ribbon, because a status label there made the
' group it sat in too wide. Progress updates still call DoEvents to keep
' PowerPoint responsive. Anything the user must see goes through PL_MsgBox.
'====================================================================
Public Sub PL_UpdateStatusBar(ByVal msg As String)
    On Error Resume Next

    ' Timer wraps at midnight; a negative gap simply allows the update.
    Dim elapsed As Single
    elapsed = Timer - m_sngLastProgressUpdate
    If elapsed >= 0 And elapsed < cPROGRESS_INTERVAL_SEC Then
        DoEvents
        Exit Sub
    End If
    m_sngLastProgressUpdate = Timer

    If Left$(msg, Len("PL Tools: ")) = "PL Tools: " Then msg = Mid$(msg, Len("PL Tools: ") + 1)
    If Len(msg) > cMAX_STATUS_LEN Then msg = Left$(msg, cMAX_STATUS_LEN - 3) & "..."
    RibbonState_SetToolStatus msg, True
    DoEvents
    On Error GoTo 0
End Sub

Public Sub PL_ClearStatusBar()
    On Error Resume Next
    m_sngLastProgressUpdate = 0
    RibbonState_ClearProgressStatus
    On Error GoTo 0
End Sub

' Shows a completed command's outcome without a blocking dialog. Keep msg
' short (about 15 characters): the marker and time take 8 of the
' cMAX_STATUS_LEN characters. The time suffix makes a repeated result refresh.
Public Sub PL_ReportResult(ByVal msg As String, Optional ByVal succeeded As Boolean = True)
    On Error Resume Next

    Dim marker As String
    If succeeded Then
        marker = ChrW$(10003)   ' check mark
    Else
        marker = ChrW$(9888)    ' warning sign
    End If

    Dim suffix As String
    suffix = " " & Format$(Now, "hh:nn")

    Dim maxMessageLen As Long
    maxMessageLen = cMAX_STATUS_LEN - Len(marker) - 1 - Len(suffix)

    msg = Trim$(msg)
    If Len(msg) > maxMessageLen Then msg = Left$(msg, maxMessageLen - 3) & "..."

    m_sngLastProgressUpdate = 0
    RibbonState_SetToolStatus marker & " " & msg & suffix, False
    On Error GoTo 0
End Sub

' Main PowerPoint window handle, used as the clipboard owner. Late bound:
' Application.HWND is not in every PowerPoint type library.
#If VBA7 Then
Public Function PL_PowerPointWindowHandle() As LongPtr
#Else
Public Function PL_PowerPointWindowHandle() As Long
#End If
    Dim app As Object
    On Error Resume Next
    Set app = Application
    PL_PowerPointWindowHandle = app.HWND
    If PL_PowerPointWindowHandle = 0 Then
        PL_PowerPointWindowHandle = FindWindowA("PPTFrameClass", vbNullString)
    End If
    On Error GoTo 0
End Function

'====================================================================
' [Color Dialog]
' Shows the Windows color dialog starting at initialRGB. Returns True and the
' chosen color when the user clicks OK; False on Cancel. A dialog that could
' not open is reported to the user, so it is not mistaken for Cancel.
'====================================================================
Public Function PL_PickColor(ByVal initialRGB As Long, ByRef chosenRGB As Long) As Boolean
    Dim cc As PL_CHOOSECOLOR
    On Error GoTo SafeExit

    cc.lStructSize = LenB(cc)
    cc.hwndOwner = GetActiveWindow()
    If cc.hwndOwner = 0 Then cc.hwndOwner = PL_PowerPointWindowHandle()
    cc.rgbResult = initialRGB
    cc.lpCustColors = VarPtr(m_lCustomColors(0))
    cc.Flags = CC_RGBINIT Or CC_FULLOPEN

    If ChooseColorW(cc) <> 0 Then
        chosenRGB = cc.rgbResult
        PL_PickColor = True
        Exit Function
    End If

    Dim dialogError As Long
    dialogError = CommDlgExtendedError()
    If dialogError <> 0 Then
        PL_MsgBox "The Windows color dialog could not open (error " & CStr(dialogError) & ").", vbExclamation, "PL Tools"
    End If
    Exit Function
SafeExit:
    PL_MsgBox "The Windows color dialog could not open." & vbCrLf & Err.Description, vbExclamation, "PL Tools"
End Function

' Mouse position in the PowerPoint window's screen pixels, the unit
' PointsToScreenPixelsX/Y return. False when Windows cannot tell.
' Office runs macros "system DPI aware" while its window is per-monitor aware:
' on a monitor whose scale differs from the one PowerPoint started with (100%
' and 150%), GetCursorPos then returns scaled coordinates. So it is read with
' the window's own DPI awareness (system aware too under "Optimize for
' compatibility"). Before Windows 10 1607 these calls do not exist (error 453)
' and the plain position is used.
Public Function PL_GetCursorScreenPos(ByRef x As Long, ByRef y As Long) As Boolean
    Dim pt As PL_POINT
    Dim gotPosition As Boolean
#If VBA7 Then
    Dim windowContext As LongPtr
    Dim previousContext As LongPtr
#Else
    Dim windowContext As Long
    Dim previousContext As Long
#End If
    On Error Resume Next
    windowContext = GetWindowDpiAwarenessContext(PL_PowerPointWindowHandle())
    If windowContext <> 0 Then previousContext = SetThreadDpiAwarenessContext(windowContext)
    gotPosition = (GetCursorPos(pt) <> 0)
    If previousContext <> 0 Then Call SetThreadDpiAwarenessContext(previousContext)
    On Error GoTo 0
    If gotPosition Then
        x = pt.x
        y = pt.y
        PL_GetCursorScreenPos = True
    End If
End Function

' Separates the next document changes from the user's previous edit so one
' Ctrl+Z reverts a whole PL Tools command and nothing before it. Call it right
' before a command's first change, after any confirmation prompt. Late bound:
' StartNewUndoEntry is missing from PowerPoint 2007.
Public Sub PL_BeginUndoEntry()
    On Error Resume Next
    Dim app As Object
    Set app = Application
    app.StartNewUndoEntry
    On Error GoTo 0
End Sub

' Resets any residual ESC keypress state before beginning a new batch command.
Public Sub PL_ResetCancelState()
    On Error Resume Next
    Call GetAsyncKeyState(VK_ESCAPE)
    On Error GoTo 0
End Sub

' Checks whether the user pressed the ESC key to request canceling a loop.
Public Function PL_IsCancelRequested() As Boolean
    On Error Resume Next
    Dim keyState As Integer
    keyState = GetAsyncKeyState(VK_ESCAPE)
    If (keyState And &H8000) <> 0 Or (keyState And &H1) <> 0 Then
        PL_IsCancelRequested = True
    End If
    On Error GoTo 0
End Function

' True when the selection marks cells of this table. Several selected cells
' arrive as a selected shape (ppSelectionShapes), not as a text selection, so a
' tool that only looks at Selection.Type changes the whole table. A table
' selected as a whole has every cell marked. In a text selection the cursor's
' own cell is marked too, so ask only when the type is ppSelectionShapes.
Public Function PL_HasSelectedCells(ByVal tbl As Table) As Boolean
    Dim r As Long
    Dim c As Long
    For r = 1 To tbl.Rows.Count
        For c = 1 To tbl.Columns.Count
            If tbl.Cell(r, c).Selected Then
                PL_HasSelectedCells = True
                Exit Function
            End If
        Next c
    Next r
End Function

' The shapes someone selected: when shapes were clicked inside a group, those
' and not the whole group (Selection.ShapeRange gives the group). Nothing when
' the selection has no shapes, such as text in the notes pane.
Public Function PL_SelectedShapes(ByVal sel As Selection) As ShapeRange
    Dim insideGroup As Boolean
    On Error Resume Next
    insideGroup = sel.HasChildShapeRange
    If insideGroup Then
        Set PL_SelectedShapes = sel.ChildShapeRange
    Else
        Set PL_SelectedShapes = sel.ShapeRange
    End If
End Function
