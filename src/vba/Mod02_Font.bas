Attribute VB_Name = "Mod02_Font"
Option Explicit

Private Const cMAX_RECURSION_DEPTH As Long = 30

' Per-command counters for the ribbon result message. Reset at the start of
' each command; incremented by the text-range workers.
Private m_lFontTextCount As Long
Private m_lRecolorCount As Long
Private m_lRecolorFailCount As Long

Public Sub ApplyFontToAllText()
    Const cRoutine As String = "ApplyFontToAllText"
    On Error GoTo ErrHandler

    If Presentations.Count = 0 Then
        PL_MsgBox "No presentation is currently open.", vbExclamation, "Error"
        Exit Sub
    End If

    Dim sld As Slide
    Dim pres As Presentation
    Set pres = ActivePresentation

    If Not PrepareFontSettings() Then GoTo CleanExit

    Dim sldCount As Long, curIdx As Long
    sldCount = pres.Slides.Count
    curIdx = 0
    m_lFontTextCount = 0
    Dim bCanceled As Boolean

    ' Loop through each slide in the active presentation
    Call PL_ResetCancelState
    PL_BeginUndoEntry
    PL_SetScreenUpdating False
    For Each sld In pres.Slides
        DoEvents
        If PL_IsCancelRequested() Then
            bCanceled = True
            Exit For
        End If
        curIdx = curIdx + 1
        PL_UpdateStatusBar "Font: slide " & CStr(curIdx) & "/" & CStr(sldCount)
        ApplyFontToSlide sld
    Next sld
    PL_ClearStatusBar
    PL_SetScreenUpdating True

    If bCanceled Then
        PL_ReportResult "Canceled", False
        PL_MsgBox "Font application was canceled by the user." & vbCrLf & _
                  curIdx & " slide(s) were processed.", vbInformation, "Canceled"
    Else
        PL_ReportResult "Font: " & CStr(m_lFontTextCount) & " texts"
        Call NotifyNoFontText
    End If

CleanExit:
    PL_ClearStatusBar
    PL_SetScreenUpdating True
    Set pres = Nothing
    Exit Sub

ErrHandler:
    PL_ClearStatusBar
    PL_MsgBox "Error #" & Err.Number & vbCrLf & Err.Description, vbCritical, cRoutine
    Resume CleanExit
End Sub

Public Sub ApplyFontToCurrentSlide()
    Const cRoutine As String = "ApplyFontToCurrentSlide"
    On Error GoTo ErrHandler

    If Presentations.Count = 0 Then
        PL_MsgBox "No presentation is currently open.", vbExclamation, "Error"
        Exit Sub
    End If

    Dim sld As Slide

    ' Normal and slide views expose the slide being edited through View.Slide.
    ' In Slide Sorter view, fall back to the first selected slide.
    On Error Resume Next
    Set sld = ActiveWindow.View.Slide
    If sld Is Nothing Then Set sld = ActiveWindow.Selection.SlideRange(1)
    On Error GoTo ErrHandler

    If sld Is Nothing Then
        PL_MsgBox "Please open or select the slide whose fonts you want to apply.", _
               vbExclamation, "No Current Slide"
        Exit Sub
    End If

    If Not PrepareFontSettings() Then GoTo CleanExit

    m_lFontTextCount = 0
    PL_BeginUndoEntry
    PL_SetScreenUpdating False
    ApplyFontToSlide sld
    PL_SetScreenUpdating True
    PL_ReportResult "Font: " & CStr(m_lFontTextCount) & " texts"
    Call NotifyNoFontText

CleanExit:
    PL_SetScreenUpdating True
    Set sld = Nothing
    Exit Sub

ErrHandler:
    PL_MsgBox "Error #" & Err.Number & vbCrLf & Err.Description, vbCritical, cRoutine
    Resume CleanExit
End Sub

Public Sub ApplyFontToSlideMasters()
    Const cRoutine As String = "ApplyFontToSlideMasters"
    On Error GoTo ErrHandler

    If Presentations.Count = 0 Then
        PL_MsgBox "No presentation is currently open.", vbExclamation, "Error"
        Exit Sub
    End If

    Dim pres As Presentation
    Set pres = ActivePresentation

    If Not PrepareFontSettings() Then GoTo CleanExit

    m_lFontTextCount = 0
    PL_BeginUndoEntry
    PL_SetScreenUpdating False

    Dim des As Design
    Dim shp As Shape
    Dim custLayout As CustomLayout
    Dim masterCount As Long
    Dim layoutCount As Long
    Dim bCanceled As Boolean

    Call PL_ResetCancelState
    For Each des In pres.Designs
        DoEvents
        If PL_IsCancelRequested() Then
            bCanceled = True
            Exit For
        End If
        PL_UpdateStatusBar "Font: master " & CStr(masterCount + 1)

        ' 1. Apply to the main slide master shapes
        If Not des.SlideMaster Is Nothing Then
            masterCount = masterCount + 1
            For Each shp In des.SlideMaster.Shapes
                DoEvents
                If PL_IsCancelRequested() Then
                    bCanceled = True
                    Exit For
                End If
                ApplyFontToShape shp
            Next shp
            If bCanceled Then Exit For

            ' 2. Apply to each custom layout inside the master
            For Each custLayout In des.SlideMaster.CustomLayouts
                DoEvents
                If PL_IsCancelRequested() Then
                    bCanceled = True
                    Exit For
                End If
                layoutCount = layoutCount + 1
                For Each shp In custLayout.Shapes
                    DoEvents
                    If PL_IsCancelRequested() Then
                        bCanceled = True
                        Exit For
                    End If
                    ApplyFontToShape shp
                Next shp
                If bCanceled Then Exit For
            Next custLayout
            If bCanceled Then Exit For
        End If
    Next des

    PL_ClearStatusBar
    PL_SetScreenUpdating True

    If bCanceled Then
        PL_ReportResult "Canceled", False
        PL_MsgBox "Font application to masters was canceled by the user.", vbInformation, "Canceled"
    Else
        PL_ReportResult "Font: " & CStr(masterCount + layoutCount) & " layouts"
    End If

CleanExit:
    PL_ClearStatusBar
    PL_SetScreenUpdating True
    Set pres = Nothing
    Exit Sub

ErrHandler:
    PL_ClearStatusBar
    PL_MsgBox "Error #" & Err.Number & vbCrLf & Err.Description, vbCritical, cRoutine
    Resume CleanExit
End Sub

' With no ribbon status label, a run that found no text would otherwise give
' no visible response at all.
Private Sub NotifyNoFontText()
    If m_lFontTextCount = 0 Then
        PL_MsgBox "No text was found to apply the fonts to.", vbInformation, "Apply Font"
    End If
End Sub

Private Function PrepareFontSettings() As Boolean
    g_sKoreanFont = Settings_GetKoreanFont()
    g_sEnglishFont = Settings_GetEnglishFont()

    If g_sKoreanFont = "" And g_sEnglishFont = "" Then
        PL_MsgBox "Please enter Asian Font or English Font in Developer > PL Tools Settings.", _
               vbExclamation, "Font Setting Required"
        Exit Function
    End If

    PrepareFontSettings = True
End Function

Private Sub ApplyFontToSlide(ByVal sld As Slide)
    Dim shp As Shape

    For Each shp In sld.Shapes
        ApplyFontToShape shp
    Next shp
End Sub

Sub ApplyFontToShape(shp As Shape, Optional ByVal depth As Long = 0)
    ' Each branch is guarded on its own. A single procedure-level handler would
    ' let one failing branch (say a media placeholder whose TextFrame raises)
    ' skip the table, smartart, and group branches that follow it.
    If shp Is Nothing Then Exit Sub
    If depth > cMAX_RECURSION_DEPTH Then Exit Sub

    On Error Resume Next

    Dim i As Long, j As Long
    Dim subShp As Shape
    Dim saNode As Object
    Dim tbl As Table
    Dim cellShp As Shape

    With shp
        ' 1. If the shape contains a standard text frame with text, apply font
        If .HasTextFrame = msoTrue Then
            If .TextFrame.HasText = msoTrue Then
                ApplyFontToTextRange .TextFrame.TextRange
            End If
        ElseIf .HasSmartArt = msoFalse Then
            ' Modern shape / TextFrame2 fallback when standard TextFrame is not present
            If .TextFrame2.HasText = msoTrue Then
                ApplyFontToTextRange2 .TextFrame2.TextRange
            End If
        End If
        Err.Clear

        ' 3. If the shape is a table, apply font to each cell safely
        If .HasTable = msoTrue Then
            Set tbl = .Table
            For i = 1 To tbl.Rows.Count
                For j = 1 To tbl.Columns.Count
                    Set cellShp = tbl.Cell(i, j).Shape
                    If cellShp.HasTextFrame = msoTrue Then
                        If cellShp.TextFrame.HasText = msoTrue Then
                            ApplyFontToTextRange cellShp.TextFrame.TextRange
                        End If
                    End If
                    Err.Clear
                Next j
            Next i
            Set tbl = Nothing
            Set cellShp = Nothing
        End If
        Err.Clear

        ' 4. If the shape is a SmartArt diagram, apply font to all diagram nodes
        If .HasSmartArt = msoTrue Then
            For Each saNode In .SmartArt.AllNodes
                If Not saNode.TextFrame2 Is Nothing Then
                    If saNode.TextFrame2.HasText = msoTrue Then
                        ApplyFontToTextRange2 saNode.TextFrame2.TextRange
                    End If
                End If
                Err.Clear
            Next saNode
            Set saNode = Nothing
        End If
        Err.Clear

        ' 5. If the shape is a chart, apply configured fonts to the chart area.
        '    Reuses ApplyFontToTextRange2 for full Korean/Latin (NameFarEast/NameAscii) support.
        If .HasChart = msoTrue Then
            ApplyFontToTextRange2 .Chart.ChartArea.Format.TextFrame2.TextRange
        End If
        Err.Clear

        ' 6. If the shape is a group, recursively apply font to each item in the group
        If .Type = msoGroup Then
            For Each subShp In .GroupItems
                ApplyFontToShape subShp, depth + 1
            Next subShp
            Set subShp = Nothing
        End If
        Err.Clear
    End With
End Sub

Sub ApplyFontToTextRange(txtRange As TextRange)
    On Error Resume Next ' Prevent errors if fonts are not available
    If txtRange Is Nothing Then Exit Sub
    m_lFontTextCount = m_lFontTextCount + 1

    Dim koreanFont As String
    Dim englishFont As String

    koreanFont = g_sKoreanFont
    englishFont = g_sEnglishFont
    If koreanFont = "" Then koreanFont = Settings_GetKoreanFont()
    If englishFont = "" Then englishFont = Settings_GetEnglishFont()

    ' Apply configured fonts only
    If koreanFont <> "" Then
        txtRange.Font.Name = koreanFont
        txtRange.Font.NameFarEast = koreanFont
    ElseIf englishFont <> "" Then
        txtRange.Font.Name = englishFont
    End If

    ' Apply English and numeric font settings
    If englishFont <> "" Then
        txtRange.Font.NameAscii = englishFont
        txtRange.Font.NameOther = englishFont
    End If

    On Error GoTo 0 ' Restore normal error handling
End Sub

Private Sub ApplyFontToTextRange2(ByVal txtRange2 As Object)
    On Error Resume Next ' Prevent errors if fonts are not available
    If txtRange2 Is Nothing Then Exit Sub
    m_lFontTextCount = m_lFontTextCount + 1

    Dim koreanFont As String
    Dim englishFont As String

    koreanFont = g_sKoreanFont
    englishFont = g_sEnglishFont
    If koreanFont = "" Then koreanFont = Settings_GetKoreanFont()
    If englishFont = "" Then englishFont = Settings_GetEnglishFont()

    ' Apply configured fonts only
    If koreanFont <> "" Then
        txtRange2.Font.Name = koreanFont
        txtRange2.Font.NameFarEast = koreanFont
    ElseIf englishFont <> "" Then
        txtRange2.Font.Name = englishFont
    End If

    ' Apply English and numeric font settings
    If englishFont <> "" Then
        txtRange2.Font.NameAscii = englishFont
        txtRange2.Font.NameOther = englishFont
    End If

    On Error GoTo 0 ' Restore normal error handling
End Sub

' =====================================================================
' Highlight: Minus & Up (Number formatting in selected shapes/tables)
' =====================================================================
Public Sub ApplyRedSelectedMinus()
    Const cRoutine As String = "ApplyRedSelectedMinus"
    On Error GoTo ErrHandler

    If Presentations.Count = 0 Then
        PL_MsgBox "No presentation is currently open.", vbExclamation, "Error"
        Exit Sub
    End If

    ' Pattern: minus numbers (-1), delta/triangle symbols + numbers, or numbers
    ' + downward arrow, each like "1.1%p" with an optional trailing arrow so the
    ' whole token is colored. The symbols are assembled from ChrW code points:
    ' the .bas source is UTF-8, but VBComponents.Import reads it in the local
    ' ANSI codepage, which turns literal non-ASCII characters into mojibake
    ' inside the built add-in.
    ' Gaps inside a token are spaces or tabs only ([ \t]*, not \s*): \s also
    ' crosses a paragraph break, which joined a paragraph ending in "-" to a
    ' positive "5%" on the next line.
    Dim sDelta As String
    sDelta = ChrW$(916) & ChrW$(9651) & ChrW$(9650) & ChrW$(9660)  ' Delta / white / black up / black down triangle

    Dim sDown As String
    sDown = ChrW$(8595)  ' down arrow

    Dim sNum As String
    sNum = RedNumberToken()

    Dim sPattern As String
    sPattern = "([" & sDelta & "][ \t]*" & sNum & "([ \t]*" & sDown & ")?" & _
               "|[-" & ChrW$(8722) & "][ \t]*" & sNum & "([ \t]*" & sDown & ")?" & _
               "|" & sNum & "[ \t]*" & sDown & ")"  ' 8722 = minus sign

    Call ProcessSelectionForNumberColor(sPattern, Settings_GetRedHighlightColorRGB())
    Exit Sub

ErrHandler:
    PL_FreezeRedraw False
    PL_MsgBox "Error #" & Err.Number & vbCrLf & Err.Description, vbCritical, cRoutine
End Sub

Public Sub ApplyRedSelectedUp()
    Const cRoutine As String = "ApplyRedSelectedUp"
    On Error GoTo ErrHandler

    If Presentations.Count = 0 Then
        PL_MsgBox "No presentation is currently open.", vbExclamation, "Error"
        Exit Sub
    End If

    ' Pattern: numbers + upward arrow. ChrW for the same import-codepage reason
    ' as ApplyRedSelectedMinus.
    Dim sPattern As String
    sPattern = "(" & RedNumberToken() & "[ \t]*" & ChrW$(8593) & ")"  ' 8593 = up arrow

    Call ProcessSelectionForNumberColor(sPattern, Settings_GetRedHighlightColorRGB())
    Exit Sub

ErrHandler:
    PL_FreezeRedraw False
    PL_MsgBox "Error #" & Err.Number & vbCrLf & Err.Description, vbCritical, cRoutine
End Sub

' Number token shared by the red-color patterns: digits, any number of [.,]
' groups (1,234,567 and 1.5 alike - a single optional group matched only
' "234,567" of "1,234,567"), optional %/%p/p suffix. Includes the full-width
' percent and p (U+FF05, U+FF50, U+FF30) that Korean IME input can produce in
' place of the ASCII characters.
Private Function RedNumberToken() As String
    Dim sPercent As String, sP As String
    sPercent = "%" & ChrW$(65285)              ' % + full-width %
    sP = "p" & ChrW$(65360) & ChrW$(65328)     ' p + full-width p/P
    RedNumberToken = "[0-9]+([.,][0-9]+)*[ \t]*([" & sPercent & "][" & sP & "]?|[" & sP & "])?"
End Function

Private Sub ProcessSelectionForNumberColor(ByVal sPattern As String, ByVal colorRGB As Long)
    Const cMSG As String = "Please select a shape, text box, or table cell with numbers to recolor."
    Const cTITLE As String = "Selection Required"

    Dim sel As Selection
    On Error Resume Next
    Set sel = ActiveWindow.Selection
    On Error GoTo 0

    If sel Is Nothing Then
        PL_MsgBox cMSG, vbExclamation, cTITLE
        Exit Sub
    End If

    Dim reg As Object
    Set reg = CreateObject("VBScript.RegExp")
    reg.Global = True
    reg.IgnoreCase = True
    reg.Pattern = sPattern

    m_lRecolorCount = 0
    m_lRecolorFailCount = 0
    PL_BeginUndoEntry

    ' Repaint suppression is what makes large tables fast: without it PowerPoint
    ' redraws the window after every recolored token.
    PL_FreezeRedraw True

    Dim itemsTouched As Long

    If sel.Type = ppSelectionShapes Then
        Dim shp As Shape
        For Each shp In sel.ShapeRange
            itemsTouched = itemsTouched + ProcessShapeForNumberColor(shp, reg, colorRGB)
        Next shp

    ElseIf sel.Type = ppSelectionText Then
        Dim selTextRange As TextRange
        Dim selTextLen As Long
        On Error Resume Next
        Set selTextRange = sel.TextRange
        selTextLen = selTextRange.Length
        On Error GoTo 0

        Dim inTable As Boolean
        Dim caretShp As Shape
        On Error Resume Next
        For Each caretShp In sel.ShapeRange
            If caretShp.HasTable = msoTrue Then inTable = True
        Next caretShp
        On Error GoTo 0

        If inTable And ColorSelectedTableCells(sel, reg, colorRGB, False) > 1 Then
            ColorSelectedTableCells sel, reg, colorRGB, True
            itemsTouched = 1
        ElseIf selTextLen > 0 Then
            ' Dragged text selection inside a table cell OR inside a standard text box/shape
            ApplyColorToMatchedRanges selTextRange, reg, colorRGB
            itemsTouched = 1
        Else
            ' Blinking caret in a cell or text box: recolor the enclosing shape/table
            On Error Resume Next
            For Each caretShp In sel.ShapeRange
                itemsTouched = itemsTouched + ProcessShapeForNumberColor(caretShp, reg, colorRGB)
            Next caretShp
            On Error GoTo 0
        End If
    End If

    PL_FreezeRedraw False
    Set reg = Nothing

    ' A token whose color could not be set is reported, not folded into
    ' "No matches" or hidden behind the success count.
    If itemsTouched = 0 Then
        PL_MsgBox cMSG, vbExclamation, cTITLE
    ElseIf m_lRecolorFailCount > 0 Then
        ' The ribbon label fits about 17 characters, too few for both counts.
        PL_ReportResult CStr(m_lRecolorFailCount) & " failed", False
        PL_MsgBox CStr(m_lRecolorCount) & " number(s) were colored." & vbCrLf & _
                  CStr(m_lRecolorFailCount) & " number(s) could not be colored.", _
                  vbExclamation, "Highlight Numbers"
    ElseIf m_lRecolorCount = 0 Then
        PL_ReportResult "No matches", False
        ' Without a ribbon status label this would otherwise look like no response.
        PL_MsgBox "No matching numbers were found in the selection.", vbInformation, "Highlight Numbers"
    Else
        PL_ReportResult CStr(m_lRecolorCount) & " colored"
    End If
End Sub

' Counts the table cells marked Selected in the current selection; also colors
' them when bApply is True. Callers first count (bApply=False) because the
' caret's own cell reports Selected=True, which must not hijack the
' whole-table caret behavior.
Private Function ColorSelectedTableCells(ByVal sel As Selection, ByVal reg As Object, _
                                         ByVal colorRGB As Long, ByVal bApply As Boolean) As Long
    On Error Resume Next

    Dim shp As Shape
    Dim r As Long, c As Long
    Dim cellCount As Long

    Dim tbl As Table
    Dim tblCell As Cell
    Dim tf As TextFrame
    For Each shp In sel.ShapeRange
        If shp.HasTable = msoTrue Then
            Set tbl = shp.Table
            For r = 1 To tbl.Rows.Count
                For c = 1 To tbl.Columns.Count
                    Set tblCell = tbl.Cell(r, c)
                    If tblCell.Selected Then
                        cellCount = cellCount + 1
                        If bApply Then
                            Set tf = tblCell.Shape.TextFrame
                            If tf.HasText = msoTrue Then
                                ApplyColorToMatchedRanges tf.TextRange, reg, colorRGB
                            End If
                        End If
                    End If
                Next c
            Next r
        End If
    Next shp

    ColorSelectedTableCells = cellCount
End Function

' Recolors matching numbers in tables, text boxes, shapes, and recurses into
' groups to find nested shapes/tables. Returns the number of items processed.
Private Function ProcessShapeForNumberColor(ByVal shp As Shape, ByVal reg As Object, _
                                            ByVal colorRGB As Long, _
                                            Optional ByVal depth As Long = 0) As Long
    If shp Is Nothing Then Exit Function
    If depth > cMAX_RECURSION_DEPTH Then Exit Function

    On Error Resume Next

    Dim itemsTouched As Long
    Dim tbl As Table
    Dim r As Long, c As Long
    Dim tf As TextFrame
    Dim subShp As Shape
    Dim saNode As Object

    With shp
        ' 1. If shape contains a table, process each cell
        If .HasTable = msoTrue Then
            Set tbl = .Table
            For r = 1 To tbl.Rows.Count
                For c = 1 To tbl.Columns.Count
                    Set tf = tbl.Cell(r, c).Shape.TextFrame
                    If tf.HasText = msoTrue Then
                        ApplyColorToMatchedRanges tf.TextRange, reg, colorRGB
                    End If
                Next c
            Next r
            Set tbl = Nothing
            itemsTouched = itemsTouched + 1
        End If
        Err.Clear

        ' 2. If shape has a standard text frame (text box, shape with text), process it
        If .HasTextFrame = msoTrue Then
            If .TextFrame.HasText = msoTrue Then
                ApplyColorToMatchedRanges .TextFrame.TextRange, reg, colorRGB
                itemsTouched = itemsTouched + 1
            End If
        ElseIf .HasSmartArt = msoFalse Then
            ' Modern shape / TextFrame2 fallback when standard TextFrame is not present
            If .TextFrame2.HasText = msoTrue Then
                ApplyColorToMatchedRanges2 .TextFrame2.TextRange, reg, colorRGB
                itemsTouched = itemsTouched + 1
            End If
        End If
        Err.Clear

        ' 3. If shape is a SmartArt diagram, process nodes
        If .HasSmartArt = msoTrue Then
            For Each saNode In .SmartArt.AllNodes
                If Not saNode.TextFrame2 Is Nothing Then
                    If saNode.TextFrame2.HasText = msoTrue Then
                        ApplyColorToMatchedRanges2 saNode.TextFrame2.TextRange, reg, colorRGB
                        itemsTouched = itemsTouched + 1
                    End If
                End If
                Err.Clear
            Next saNode
            Set saNode = Nothing
        End If
        Err.Clear

        ' 4. If shape is a group, recursively process its items
        If .Type = msoGroup Then
            For Each subShp In .GroupItems
                itemsTouched = itemsTouched + ProcessShapeForNumberColor(subShp, reg, colorRGB, depth + 1)
            Next subShp
            Set subShp = Nothing
        End If
        Err.Clear
    End With

    ProcessShapeForNumberColor = itemsTouched
End Function

Private Sub ApplyColorToMatchedRanges(ByVal txtRange As TextRange, ByVal reg As Object, ByVal colorRGB As Long)
    On Error Resume Next
    If txtRange Is Nothing Then Exit Sub

    Dim s As String
    s = txtRange.Text
    If Len(s) = 0 Then Exit Sub
    ' Every pattern requires a digit, so label/header cells skip the regex cost.
    If Not s Like "*#*" Then Exit Sub

    Dim matches As Object
    Set matches = reg.Execute(s)
    If matches Is Nothing Then Exit Sub

    Dim match As Object
    Dim spanStart As Long, spanLen As Long
    For Each match In matches
        If RedMatchSpan(s, match.FirstIndex + 1, match.Length, spanStart, spanLen) Then
            Err.Clear
            txtRange.Characters(spanStart, spanLen).Font.Color.RGB = colorRGB
            If Err.Number = 0 Then
                m_lRecolorCount = m_lRecolorCount + 1
            Else
                m_lRecolorFailCount = m_lRecolorFailCount + 1
            End If
        End If
    Next match
    On Error GoTo 0
End Sub

Private Sub ApplyColorToMatchedRanges2(ByVal txtRange2 As Object, ByVal reg As Object, ByVal colorRGB As Long)
    On Error Resume Next
    If txtRange2 Is Nothing Then Exit Sub

    Dim s As String
    s = txtRange2.Text
    If Len(s) = 0 Then Exit Sub
    ' Every pattern requires a digit, so label/header cells skip the regex cost.
    If Not s Like "*#*" Then Exit Sub

    Dim matches As Object
    Set matches = reg.Execute(s)
    If matches Is Nothing Then Exit Sub

    ' TextRange2 (SmartArt nodes, TextFrame2-only shapes) has an Office Font2
    ' object, which has no Color property: Font.Color raised error 438 under the
    ' Resume Next above, so nothing was colored while the count still grew.
    ' Font2 colors text through Fill.ForeColor.
    Dim match As Object
    Dim spanStart As Long, spanLen As Long
    For Each match In matches
        If RedMatchSpan(s, match.FirstIndex + 1, match.Length, spanStart, spanLen) Then
            Err.Clear
            txtRange2.Characters(spanStart, spanLen).Font.Fill.ForeColor.RGB = colorRGB
            If Err.Number = 0 Then
                m_lRecolorCount = m_lRecolorCount + 1
            Else
                m_lRecolorFailCount = m_lRecolorFailCount + 1
            End If
        End If
    Next match
    On Error GoTo 0
End Sub

' Decides which part of a regex match to color. Returns False when the match
' must be left alone; otherwise spanStart/spanLen (1-based) give the characters.
'
' First the span is cleaned: spaces or tabs that the pattern swallowed after the
' number are dropped (A-1 + space), and a p "unit" glued to a following ASCII
' letter is the start of a word, not %p/p (5pack), so it is dropped too.
'
' An ASCII hyphen is often a separator, not a negative sign. The deciding text
' is the run of ASCII letters, digits, % / full-width % / p and number-internal
' "." or "," (1,234 and 0.5, not the list comma in 3%,-5%) before the hyphen -
' glued to it, or, when the hyphen is spaced on both sides (3% - 5%), before
' the spaces:
'   no run (space, bracket, Korean letter, delta sign, comma, start of text)
'       -> negative: -5%, (-3.2%p), Delta-3.5%p, Korean label-3%, -3%,-5%,
'          1,234 -3.2% (value then change: the hyphen is not spaced on both sides)
'   run starts with a digit
'       -> separator: 2024-05-01, 010-1234-5678, 1-5, 3%-5%, 1%p-5%p,
'          1,000-2,000, 3% - 5%
'   run starts with a letter (a label or identifier)
'       -> negative when the number has a unit or arrow: YoY-5%, OPM-0.8%p, FY24-5%
'       -> separator for a bare number: A-1, Model-85, SKU-5pack
' The real minus sign U+2212 is always negative: nobody types it in a date,
' phone number or range (vs-5% written with U+2212 stays red).
' When a skipped match ends in a down arrow (1-5 + arrow), the arrow still marks
' a decrease, so only the number and arrow after the separator are colored.
' Every Minus-pattern branch that starts with a sign is followed by [ \t]* and a
' digit, so skipping to the first digit lands on the number.
Private Function RedMatchSpan(ByVal s As String, ByVal matchStart As Long, ByVal matchLen As Long, _
                              ByRef spanStart As Long, ByRef spanLen As Long) As Boolean
    spanStart = matchStart
    spanLen = TrimRedSpanEnd(s, matchStart, matchLen)
    If spanLen > 0 Then
        If IsRedPUnitChar(Mid$(s, spanStart + spanLen - 1, 1)) And _
           IsAsciiLetterChar(Mid$(s, spanStart + spanLen, 1)) Then
            spanLen = TrimRedSpanEnd(s, spanStart, spanLen - 1)
        End If
    End If
    If spanLen <= 0 Then Exit Function

    ' Only the ASCII hyphen can be a separator.
    If Mid$(s, spanStart, 1) <> "-" Or spanStart = 1 Then
        RedMatchSpan = True
        Exit Function
    End If

    Dim runEnd As Long
    Dim runStart As Long
    Dim afterHyphen As String
    runEnd = spanStart - 1
    afterHyphen = Mid$(s, spanStart + 1, 1)
    If afterHyphen = " " Or afterHyphen = vbTab Then
        ' Spaced hyphen: look at the text before the spaces.
        Do While runEnd >= 1
            If Mid$(s, runEnd, 1) <> " " And Mid$(s, runEnd, 1) <> vbTab Then Exit Do
            runEnd = runEnd - 1
        Loop
    End If
    If runEnd < 1 Then
        RedMatchSpan = True
        Exit Function
    End If

    runStart = RedRunStart(s, runEnd)
    If runStart > runEnd Then
        RedMatchSpan = True
        Exit Function
    End If

    Dim lastChar As String
    lastChar = Mid$(s, spanStart + spanLen - 1, 1)

    If IsAsciiLetterChar(Mid$(s, runStart, 1)) Then
        ' A unit (%, %p, p) or arrow ends the token in a non-digit.
        If Not IsAsciiDigitChar(lastChar) Then
            RedMatchSpan = True
            Exit Function
        End If
    End If

    If lastChar <> ChrW$(8595) Then Exit Function  ' 8595 = down arrow

    Do While spanLen > 0
        If IsAsciiDigitChar(Mid$(s, spanStart, 1)) Then Exit Do
        spanStart = spanStart + 1
        spanLen = spanLen - 1
    Loop
    RedMatchSpan = (spanLen > 0)
End Function

' Compare against ASCII codes only: AscW returns a signed Integer, so any
' character above U+7FFF (full-width %, arrows) comes back negative.
Private Function IsAsciiDigitChar(ByVal ch As String) As Boolean
    If Len(ch) = 0 Then Exit Function
    Dim code As Long
    code = AscW(ch)
    IsAsciiDigitChar = (code >= 48 And code <= 57)
End Function

Private Function IsAsciiLetterChar(ByVal ch As String) As Boolean
    If Len(ch) = 0 Then Exit Function
    Dim code As Long
    code = AscW(ch)
    IsAsciiLetterChar = (code >= 65 And code <= 90) Or (code >= 97 And code <= 122)
End Function

' Start of the run of word/number characters that ends at runEnd (runEnd + 1
' when there is none). "." and "," count only between two digits.
Private Function RedRunStart(ByVal s As String, ByVal runEnd As Long) As Long
    Dim p As Long
    Dim ch As String
    p = runEnd
    Do While p >= 1
        ch = Mid$(s, p, 1)
        If ch = "," Or ch = "." Then
            If p <= 1 Then Exit Do
            If Not IsAsciiDigitChar(Mid$(s, p - 1, 1)) Then Exit Do
            If Not IsAsciiDigitChar(Mid$(s, p + 1, 1)) Then Exit Do
        ElseIf Not IsRedRunChar(ch) Then
            Exit Do
        End If
        p = p - 1
    Loop
    RedRunStart = p + 1
End Function

' Length of the span with trailing whitespace (space, tab, CR, LF, vertical
' tab, form feed) removed.
Private Function TrimRedSpanEnd(ByVal s As String, ByVal spanStart As Long, ByVal spanLen As Long) As Long
    Dim ch As String
    Do While spanLen > 0
        ch = Mid$(s, spanStart + spanLen - 1, 1)
        If ch <> " " And ch <> vbTab And ch <> vbCr And ch <> vbLf And _
           ch <> Chr$(11) And ch <> Chr$(12) Then Exit Do
        spanLen = spanLen - 1
    Loop
    TrimRedSpanEnd = spanLen
End Function

' The p unit in its ASCII and full-width (U+FF50, U+FF30) forms.
Private Function IsRedPUnitChar(ByVal ch As String) As Boolean
    IsRedPUnitChar = (ch = "p" Or ch = "P" Or ch = ChrW$(65360) Or ch = ChrW$(65328))
End Function

' Characters of the word or number before a hyphen ("." and "," are handled in
' RedRunStart, because they belong to the run only between two digits).
Private Function IsRedRunChar(ByVal ch As String) As Boolean
    IsRedRunChar = IsAsciiDigitChar(ch) Or IsAsciiLetterChar(ch) Or _
                   ch = "%" Or ch = ChrW$(65285) Or IsRedPUnitChar(ch)
End Function
