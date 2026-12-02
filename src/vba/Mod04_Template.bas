Attribute VB_Name = "Mod04_Template"
Option Explicit

Private Const cSHAPE_TITLE_LINE As String = "PL_SlideTitleLine"
Private Const cSHAPE_TITLE_TEXT As String = "PL_SlideTitleText"
Private Const cSHAPE_SECURITY_STAMP As String = "PL_Security_Stamp"
Private Const cSHAPE_SECTION_PAGE_NUM As String = "PL_Section_PageNum"
Private Const cPAGE_MODE_WHOLE_SLIDES As Long = 0
Private Const cPAGE_MODE_SECTION_SLIDE As Long = 1

' Badge: shapes are named PL_Badge_<label> and tagged PL_BADGE.
Private Const cBADGE_NAME_PREFIX As String = "PL_Badge"
Private Const cBADGE_TAG As String = "PL_BADGE"
' Last position made per presentation in this session (key: presentation path or name).
Private m_oBadgeLast As Object
' Set when the badge style changes: until the next badge is made, a badge added
' with no badge selected is the first (1, A, a). One flag for all presentations.
Private m_bBadgeRestart As Boolean

Private m_bFooterCleanupCanceled As Boolean
Private m_bSecurityStampCanceled As Boolean

' Default stamp caption fallback, integrated with Mod05_Settings.
Private Const cTITLE_LINE_TOP As Single = 36

' How far a shape may extend past the title line and still count as "above" it.
Private Const cSTAMP_BAND_TOLERANCE As Single = 6

' How far the shape's horizontal centre may drift from the slide centre, as a
' fraction of slide width, and still count as centred.
Private Const cSTAMP_CENTER_TOLERANCE_RATIO As Single = 0.1

' =====================================================================
' Badge (Template Tools > Add Badge, Badge Settings)
' =====================================================================
' Adds the next badge (circle or rounded square) to the slide being viewed and
' selects it. A badge holds a position written in the chosen style:
' 1, 2, 3 / A, B, C (Z, AA, AB) / a, b, c.
' Position: a selected PL Tools badge whose text reads as a position in any
'   style ("10", "C", "c") -> that position + 1, written in the chosen style;
'   otherwise 1 right after the style was changed; otherwise the last position
'   made in this presentation this session + 1; with none yet, the highest
'   badge position in the presentation + 1 (1 at first).
' Place: at the mouse pointer when it is over the slide (the command was run
'   from the keyboard, e.g. a Quick Access Toolbar Alt+number shortcut);
'   otherwise next to the selected badge, then next to the highest badge on
'   the slide, then next to the selected shape, else the top-left corner.
Public Sub AddNumberBadge()
    Const cRoutine As String = "AddNumberBadge"
    On Error GoTo ErrHandler

    If Presentations.Count = 0 Then
        PL_MsgBox "No presentation is currently open.", vbExclamation, "Badge"
        Exit Sub
    End If

    Dim win As DocumentWindow
    Set win = ActiveWindow
    Dim sld As Slide
    On Error Resume Next
    Set sld = win.View.Slide
    On Error GoTo ErrHandler
    If sld Is Nothing Then
        PL_MsgBox "Open a slide in Normal view, then add the badge.", vbExclamation, "Badge"
        Exit Sub
    End If

    Dim pres As Presentation
    Set pres = sld.Parent

    Dim selectedBadge As Shape
    Dim selectedShape As Shape
    Call GetSelectedBadge(win, selectedBadge, selectedShape)

    Dim number As Long
    number = NextBadgeNumber(pres, selectedBadge)

    Dim sizePt As Single
    sizePt = Settings_GetBadgeSize() * 72!

    Dim leftPos As Single
    Dim topPos As Single
    Call BadgePosition(win, sld, sizePt, selectedBadge, selectedShape, leftPos, topPos)

    PL_BeginUndoEntry
    Dim shp As Shape
    Set shp = CreateBadgeShape(sld, number, leftPos, topPos, sizePt)

    ' Selecting can fail outside the slide pane; the badge itself is complete.
    On Error Resume Next
    shp.Select msoTrue
    On Error GoTo ErrHandler
    Call RememberBadgeNumber(pres, number)
    PL_ReportResult "Badge " & BadgeLabel(number)
    Exit Sub

ErrHandler:
    PL_MsgBox "Error #" & Err.Number & vbCrLf & Err.Description, vbCritical, cRoutine
End Sub

Private Function IsBadgeShape(ByVal shp As Shape) As Boolean
    On Error Resume Next
    If Left$(shp.Name, Len(cBADGE_NAME_PREFIX)) = cBADGE_NAME_PREFIX Then IsBadgeShape = True
    If Not IsBadgeShape Then IsBadgeShape = (shp.Tags(cBADGE_TAG) <> "")
End Function

' The position written in a badge (0 or more), or -1 when its text is not one.
Private Function BadgeNumber(ByVal shp As Shape) As Long
    Dim t As String
    On Error Resume Next
    t = Trim$(shp.TextFrame.TextRange.Text)
    On Error GoTo 0
    BadgeNumber = BadgeTextNumber(t)
End Function

' "7" -> 7, "C" or "c" -> 3, "AA" -> 27; -1 for anything else ("Step", "Ab", "1a").
Private Function BadgeTextNumber(ByVal t As String) As Long
    BadgeTextNumber = -1
    If Len(t) = 0 Then Exit Function
    If Not (t Like "*[!0-9]*") Then
        If Len(t) <= 6 Then BadgeTextNumber = CLng(t)
        Exit Function
    End If
    If Len(t) > 3 Then Exit Function
    Dim u As String
    u = UCase$(t)
    If t <> u And t <> LCase$(t) Then Exit Function
    If u Like "*[!A-Z]*" Then Exit Function
    Dim i As Long
    Dim n As Long
    For i = 1 To Len(u)
        n = n * 26 + (Asc(Mid$(u, i, 1)) - 64)
    Next i
    BadgeTextNumber = n
End Function

' A position written in the chosen badge style: 27 -> "27", "AA" or "aa".
Private Function BadgeLabel(ByVal number As Long) As String
    Dim style As String
    style = Settings_GetBadgeStyle()
    If style = "number" Or number < 1 Then
        BadgeLabel = CStr(number)
        Exit Function
    End If
    Dim n As Long
    Dim s As String
    n = number
    Do While n > 0
        n = n - 1
        s = Chr$(65 + (n Mod 26)) & s
        n = n \ 26
    Loop
    If style = "lower" Then s = LCase$(s)
    BadgeLabel = s
End Function

' Called when the badge style changes: the next badge starts again at 1, A or a.
Public Sub Badge_RestartSequence()
    m_bBadgeRestart = True
End Sub

' The selected badge (when the selection is one) and the first selected shape.
Private Sub GetSelectedBadge(ByVal win As DocumentWindow, ByRef badge As Shape, ByRef firstShape As Shape)
    On Error GoTo SafeExit
    Dim sel As Selection
    Set sel = win.Selection
    If sel.Type = ppSelectionShapes Or sel.Type = ppSelectionText Then
        Set firstShape = sel.ShapeRange(1)
        If IsBadgeShape(firstShape) Then Set badge = firstShape
    End If
SafeExit:
End Sub

Private Function NextBadgeNumber(ByVal pres As Presentation, ByVal selectedBadge As Shape) As Long
    If Not selectedBadge Is Nothing Then
        If BadgeNumber(selectedBadge) >= 0 Then
            NextBadgeNumber = BadgeNumber(selectedBadge) + 1
            Exit Function
        End If
    End If
    If m_bBadgeRestart Then
        NextBadgeNumber = 1
        Exit Function
    End If
    Dim lastNumber As Long
    lastNumber = RememberedBadgeNumber(pres)
    If lastNumber = 0 Then lastNumber = HighestBadgeNumber(pres, Nothing)
    NextBadgeNumber = lastNumber + 1
End Function

Private Function BadgeKey(ByVal pres As Presentation) As String
    On Error Resume Next
    BadgeKey = LCase$(pres.FullName)
    If BadgeKey = "" Then BadgeKey = LCase$(pres.Name)
End Function

Private Function RememberedBadgeNumber(ByVal pres As Presentation) As Long
    If m_oBadgeLast Is Nothing Then Exit Function
    If m_oBadgeLast.Exists(BadgeKey(pres)) Then RememberedBadgeNumber = m_oBadgeLast(BadgeKey(pres))
End Function

Private Sub RememberBadgeNumber(ByVal pres As Presentation, ByVal number As Long)
    If m_oBadgeLast Is Nothing Then Set m_oBadgeLast = CreateObject("Scripting.Dictionary")
    m_oBadgeLast(BadgeKey(pres)) = number
    m_bBadgeRestart = False
End Sub

' Highest badge position in the presentation, or on one slide when onlySlide is set.
Private Function HighestBadgeNumber(ByVal pres As Presentation, ByVal onlySlide As Slide, _
                                    Optional ByRef highestShape As Shape) As Long
    Dim sld As Slide
    Dim shp As Shape
    Dim n As Long
    Dim onlyId As Long
    ' Compare slides by SlideID: two references to one slide need not be "Is"-equal.
    If Not onlySlide Is Nothing Then onlyId = onlySlide.SlideID
    For Each sld In pres.Slides
        If onlyId = 0 Or sld.SlideID = onlyId Then
            For Each shp In sld.Shapes
                If IsBadgeShape(shp) Then
                    n = BadgeNumber(shp)
                    If n > HighestBadgeNumber Then
                        HighestBadgeNumber = n
                        Set highestShape = shp
                    End If
                End If
            Next shp
        End If
    Next sld
End Function

' Top-left corner for the new badge (see AddNumberBadge).
Private Sub BadgePosition(ByVal win As DocumentWindow, ByVal sld As Slide, ByVal sizePt As Single, _
                          ByVal selectedBadge As Shape, ByVal selectedShape As Shape, _
                          ByRef leftPos As Single, ByRef topPos As Single)
    Dim slideW As Single
    Dim slideH As Single
    slideW = sld.Parent.PageSetup.SlideWidth
    slideH = sld.Parent.PageSetup.SlideHeight

    ' 1. Mouse pointer over the slide.
    Dim cx As Long
    Dim cy As Long
    Dim px As Single
    Dim py As Single
    If PL_GetCursorScreenPos(cx, cy) Then
        If CursorToSlidePoints(win, cx, cy, px, py) Then
            If px >= 0 And py >= 0 And px <= slideW And py <= slideH Then
                leftPos = px - sizePt / 2
                topPos = py - sizePt / 2
                GoTo Clamp
            End If
        End If
    End If

    ' 2. Next to the selected badge, 3. the highest badge on this slide,
    ' 4. the selected shape, 5. the top-left corner.
    Dim anchorShape As Shape
    If Not selectedBadge Is Nothing Then
        Set anchorShape = selectedBadge
    Else
        Dim highest As Shape
        If HighestBadgeNumber(sld.Parent, sld, highest) > 0 Then Set anchorShape = highest
    End If
    If Not anchorShape Is Nothing Then
        leftPos = anchorShape.Left + anchorShape.Width + sizePt * 0.4!
        topPos = anchorShape.Top
        If leftPos + sizePt > slideW Then
            leftPos = 18!
            topPos = anchorShape.Top + anchorShape.Height + sizePt * 0.4!
        End If
    ElseIf Not selectedShape Is Nothing Then
        leftPos = selectedShape.Left - sizePt / 2
        topPos = selectedShape.Top - sizePt / 2
    Else
        leftPos = 18!
        topPos = 18!
    End If

Clamp:
    If leftPos < 0 Then leftPos = 0
    If topPos < 0 Then topPos = 0
    If leftPos > slideW - sizePt Then leftPos = slideW - sizePt
    If topPos > slideH - sizePt Then topPos = slideH - sizePt
End Sub

' Screen pixels -> slide points through the window's own conversion (zoom and
' scroll included). False when the window cannot convert (not Normal view).
Private Function CursorToSlidePoints(ByVal win As DocumentWindow, ByVal cx As Long, ByVal cy As Long, _
                                     ByRef px As Single, ByRef py As Single) As Boolean
    On Error GoTo SafeExit
    Dim x0 As Single, x1 As Single, y0 As Single, y1 As Single
    x0 = win.PointsToScreenPixelsX(0)
    x1 = win.PointsToScreenPixelsX(1000)
    y0 = win.PointsToScreenPixelsY(0)
    y1 = win.PointsToScreenPixelsY(1000)
    If x1 = x0 Or y1 = y0 Then Exit Function
    px = (cx - x0) * 1000! / (x1 - x0)
    py = (cy - y0) * 1000! / (y1 - y0)
    CursorToSlidePoints = True
SafeExit:
End Function

Private Function CreateBadgeShape(ByVal sld As Slide, ByVal number As Long, ByVal leftPos As Single, _
                                  ByVal topPos As Single, ByVal sizePt As Single) As Shape
    Dim shapeType As Long
    If Settings_GetBadgeShape() = "square" Then
        shapeType = msoShapeRoundedRectangle
    Else
        shapeType = msoShapeOval
    End If

    Dim label As String
    label = BadgeLabel(number)

    Dim shp As Shape
    Set shp = sld.Shapes.AddShape(shapeType, leftPos, topPos, sizePt, sizePt)
    On Error GoTo Failed
    shp.Name = cBADGE_NAME_PREFIX & "_" & label
    shp.Tags.Add cBADGE_TAG, "1"
    If shapeType = msoShapeRoundedRectangle Then
        On Error Resume Next
        shp.Adjustments(1) = 0.22
        On Error GoTo Failed
    End If
    shp.Line.Visible = msoFalse
    shp.Shadow.Visible = msoFalse
    shp.Fill.Visible = msoTrue
    shp.Fill.Solid
    shp.Fill.ForeColor.RGB = Settings_HexToRGB(Settings_GetBadgeFillColor())

    ' Smaller type for two and three characters so the label fits the badge.
    Dim fontScale As Single
    Select Case Len(label)
        Case 1: fontScale = 0.62!
        Case 2: fontScale = 0.5!
        Case Else: fontScale = 0.4!
    End Select

    With shp.TextFrame
        .AutoSize = ppAutoSizeNone
        .WordWrap = msoFalse
        .MarginLeft = 0
        .MarginRight = 0
        .MarginTop = 0
        .MarginBottom = 0
        .VerticalAnchor = msoAnchorMiddle
        With .TextRange
            .Text = label
            .ParagraphFormat.Alignment = ppAlignCenter
            .Font.Name = TemplateEnglishFont()
            .Font.Bold = msoTrue
            .Font.Size = sizePt * fontScale
            .Font.Color.RGB = Settings_HexToRGB(Settings_GetBadgeTextColor())
        End With
    End With
    Set CreateBadgeShape = shp
    Exit Function

Failed:
    Dim errNumber As Long
    Dim errDescription As String
    errNumber = Err.Number
    errDescription = Err.Description
    On Error Resume Next
    shp.Delete
    On Error GoTo 0
    Err.Raise errNumber, "CreateBadgeShape", errDescription
End Function

' Configured English font, with sensible fallbacks.
Private Function TemplateEnglishFont() As String
    Dim f As String
    f = g_sEnglishFont
    If f = "" Then f = Settings_GetEnglishFont()
    If f = "" Then f = "Arial Narrow"
    TemplateEnglishFont = f
End Function

' Configured Korean font, with sensible fallbacks (used for CJK page-number prefixes).
Private Function TemplateKoreanFont() As String
    Dim f As String
    f = g_sKoreanFont
    If f = "" Then f = Settings_GetKoreanFont()
    If f = "" Then f = "Malgun Gothic"
    TemplateKoreanFont = f
End Function

Private Function TemplateSecurityStampText() As String
    Dim s As String
    s = Settings_GetSecurityStampText()
    If s = "" Then s = cDEFAULT_SECURITY_STAMP
    TemplateSecurityStampText = s
End Function

' =====================================================================
' Add Slide Title and Line
' =====================================================================
Public Sub AddSlideTitleLine()
    Const cRoutine As String = "AddSlideTitleLine"
    On Error GoTo ErrHandler

    ' Defensive check
    If Presentations.Count = 0 Then
        PL_MsgBox "No presentation is currently open.", vbExclamation, "Error"
        Exit Sub
    End If

    Dim sldRange As SlideRange
    On Error Resume Next
    Set sldRange = ActiveWindow.Selection.SlideRange
    On Error GoTo ErrHandler

    If sldRange Is Nothing Then
        PL_MsgBox "Please select at least one slide.", vbExclamation, "No Slide Selected"
        Exit Sub
    End If

    Dim dividerTop As Single
    Dim dividerWeight As Single
    Dim dividerColorRGB As Long
    Dim titleFontSize As Single
    dividerTop = Settings_GetDividerTop()
    dividerWeight = Settings_GetDividerWeight()
    dividerColorRGB = Settings_GetDividerColorRGB()
    titleFontSize = Settings_GetTitleFontSize()

    Dim sld As Slide
    Dim processedCount As Long
    Dim bCanceled As Boolean

    Call PL_ResetCancelState
    PL_BeginUndoEntry
    PL_SetScreenUpdating False
    For Each sld In sldRange
        DoEvents
        If PL_IsCancelRequested() Then
            bCanceled = True
            Exit For
        End If

        Dim pres As Presentation
        Set pres = sld.Parent

        Dim sldWidth As Single
        sldWidth = pres.PageSetup.SlideWidth

        ' 1. Add Line at configured dividerTop
        Dim lineShape As Shape
        DeleteShapeIfExists sld, cSHAPE_TITLE_LINE

        Set lineShape = sld.Shapes.AddLine(0, dividerTop, sldWidth, dividerTop)
        lineShape.Name = cSHAPE_TITLE_LINE
        With lineShape.Line
            .Weight = dividerWeight
            .ForeColor.RGB = dividerColorRGB
        End With

        ' 2. Add Text Box (Between Top and Line, Left Aligned). A refresh keeps
        '    the title the user typed; only size, color and position change.
        Dim txtShape As Shape
        Dim existingTitle As String
        Dim hadTitleBox As Boolean
        hadTitleBox = TryGetTitleText(sld, existingTitle)
        DeleteShapeIfExists sld, cSHAPE_TITLE_TEXT

        Dim marginLeft As Single
        marginLeft = 15

        Dim effectiveFontSize As Single
        effectiveFontSize = titleFontSize
        If effectiveFontSize > (dividerTop - 6!) Then
            effectiveFontSize = dividerTop - 6!
            If effectiveFontSize < 8! Then effectiveFontSize = 8!
        End If

        Dim boxHeight As Single
        boxHeight = effectiveFontSize * 1.35!
        Dim topPos As Single
        topPos = dividerTop - boxHeight - 2!
        If topPos < 2! Then
            topPos = 2!
            boxHeight = dividerTop - topPos - 1!
            If effectiveFontSize > (boxHeight * 0.85!) Then
                effectiveFontSize = boxHeight * 0.85!
                If effectiveFontSize < 6! Then effectiveFontSize = 6!
            End If
        End If

        Set txtShape = sld.Shapes.AddTextbox(msoTextOrientationHorizontal, marginLeft, topPos, 400, boxHeight)
        txtShape.Name = cSHAPE_TITLE_TEXT

        With txtShape.TextFrame
            .AutoSize = ppAutoSizeNone
            .WordWrap = msoFalse
            .MarginLeft = 0
            .MarginRight = 0
            .MarginTop = 0
            .MarginBottom = 0
            .VerticalAnchor = msoAnchorBottom
        End With

        With txtShape.TextFrame.TextRange
            If hadTitleBox Then
                .Text = existingTitle
            Else
                .Text = "Slide Title"
            End If
            .Font.Name = TemplateEnglishFont()
            .Font.Size = effectiveFontSize
            .Font.Bold = msoTrue
            .Font.Color.RGB = dividerColorRGB
            .ParagraphFormat.Alignment = ppAlignLeft
        End With

        ' Final safety guard: ensure shape never extends below divider
        If txtShape.Top + txtShape.Height >= dividerTop Then
            txtShape.Height = dividerTop - txtShape.Top - 1!
        End If
        processedCount = processedCount + 1
    Next sld
    PL_SetScreenUpdating True

    If bCanceled Then
        PL_ReportResult "Canceled", False
        PL_MsgBox "Add Title & Divider was canceled by the user." & vbCrLf & _
                  processedCount & " slide(s) were processed.", vbInformation, "Canceled"
    Else
        PL_ReportResult "Title: " & CStr(sldRange.Count) & " slides"
    End If
    Exit Sub

ErrHandler:
    PL_SetScreenUpdating True
    PL_MsgBox "Error #" & Err.Number & vbCrLf & Err.Description, vbCritical, cRoutine
End Sub

' =====================================================================
' Apply "Internal Use Only" Stamp
' =====================================================================
Public Sub ApplySecurityLabel()
    Const cRoutine As String = "ApplySecurityLabel"
    On Error GoTo ErrHandler

    ' Defensive check
    If Presentations.Count = 0 Then
        PL_MsgBox "No presentation is currently open.", vbExclamation, "Error"
        Exit Sub
    End If

    Dim sld As Slide
    Dim shp As Shape
    Dim pres As Presentation
    Set pres = ActivePresentation

    If pres.Slides.Count = 0 Then
        PL_MsgBox "This presentation has no slides.", vbExclamation, "Error"
        Exit Sub
    End If

    Dim sldWidth As Single, boxWidth As Single, boxHeight As Single
    sldWidth = pres.PageSetup.SlideWidth
    boxWidth = 200

    Dim dividerTop As Single
    dividerTop = Settings_GetDividerTop()

    ' Position: Top Center, sitting safely above dividerTop
    Dim topPosition As Single
    If dividerTop <= 32! Then
        topPosition = 2!
    ElseIf dividerTop <= 40! Then
        topPosition = 4!
    Else
        topPosition = 5!
    End If

    boxHeight = dividerTop - topPosition - 2!
    If boxHeight > 22! Then boxHeight = 22!
    If boxHeight < 14! Then boxHeight = 14!

    Dim stampCaption As String
    stampCaption = TemplateSecurityStampText()

    Call PL_ResetCancelState
    m_bSecurityStampCanceled = False
    PL_BeginUndoEntry
    PL_SetScreenUpdating False

    Dim bCanceled As Boolean

    ' 1. Clean up any existing stamp shapes in Slide Masters and Custom Layouts
    DeleteSecurityStampsFromMasters pres, sldWidth
    If m_bSecurityStampCanceled Then bCanceled = True

    ' 2. Clean up and apply on all slides
    If Not bCanceled Then
        For Each sld In pres.Slides
            DoEvents
            If PL_IsCancelRequested() Then
                bCanceled = True
                Exit For
            End If
            ' Clean up any existing stamp shapes (by PL Tools name prefix, or by
            ' stamp text found inside the stamp band).
            DeleteSecurityStamps sld, sldWidth
            If m_bSecurityStampCanceled Then
                bCanceled = True
                Exit For
            End If

            Set shp = sld.Shapes.AddTextbox(msoTextOrientationHorizontal, (sldWidth - boxWidth) / 2, topPosition, boxWidth, boxHeight)
            shp.Name = cSHAPE_SECURITY_STAMP

        With shp.TextFrame
            .AutoSize = ppAutoSizeNone
            .WordWrap = msoFalse
            .MarginBottom = 0
            .MarginLeft = 0
            .MarginRight = 0
            .MarginTop = 0
            .VerticalAnchor = msoAnchorMiddle
        End With

        With shp.TextFrame.TextRange
            .Text = stampCaption
            .Font.Name = "Arial Narrow"
            .Font.NameAscii = "Arial Narrow"
            .Font.NameFarEast = TemplateKoreanFont()
            .Font.Size = 11
            .Font.Color.RGB = Settings_GetStampColorRGB() ' Stamp Settings > Stamp Color (default gray)
            .Font.Bold = msoFalse ' Not bold
            .ParagraphFormat.Alignment = ppAlignCenter
        End With
    Next sld
    End If
    PL_SetScreenUpdating True

    If bCanceled Then
        PL_ReportResult "Canceled", False
        PL_MsgBox "Apply Slide Stamp was canceled by the user.", vbInformation, "Canceled"
    Else
        PL_ReportResult "Stamp applied"
        PL_MsgBox "Slide stamp ('" & stampCaption & "') applied to all slides (Top Center).", vbInformation, "Success"
    End If
    Exit Sub

ErrHandler:
    PL_SetScreenUpdating True
    PL_MsgBox "Error #" & Err.Number & vbCrLf & Err.Description, vbCritical, cRoutine
End Sub

Public Sub ClearSecurityLabel()
    Const cRoutine As String = "ClearSecurityLabel"
    On Error GoTo ErrHandler

    If Presentations.Count = 0 Then
        PL_MsgBox "No presentation is currently open.", vbExclamation, "Error"
        Exit Sub
    End If

    Dim pres As Presentation
    Set pres = ActivePresentation

    If PL_MsgBox("Are you sure you want to clear slide stamps from all slides and slide masters?", _
              vbQuestion + vbYesNo, "Clear Slide Stamp") <> vbYes Then
        Exit Sub
    End If

    Dim sldWidth As Single
    sldWidth = pres.PageSetup.SlideWidth

    Dim bCanceled As Boolean
    Call PL_ResetCancelState
    m_bSecurityStampCanceled = False
    PL_BeginUndoEntry
    PL_SetScreenUpdating False

    ' 1. Delete from all regular slides
    Dim sld As Slide
    For Each sld In pres.Slides
        DoEvents
        If PL_IsCancelRequested() Then
            bCanceled = True
            Exit For
        End If
        DeleteSecurityStamps sld, sldWidth
        If m_bSecurityStampCanceled Then
            bCanceled = True
            Exit For
        End If
    Next sld

    If Not bCanceled Then
        ' 2. Delete from all Slide Masters and Custom Layouts
        DeleteSecurityStampsFromMasters pres, sldWidth
        If m_bSecurityStampCanceled Then bCanceled = True
    End If

    PL_SetScreenUpdating True

    If bCanceled Then
        PL_ReportResult "Canceled", False
        PL_MsgBox "Clear Slide Stamp was canceled by the user.", vbInformation, "Canceled"
    Else
        PL_ReportResult "Stamps cleared"
        PL_MsgBox "Slide stamp(s) cleared from all slides and slide masters.", vbInformation, "Clear Slide Stamp"
    End If
    Exit Sub

ErrHandler:
    PL_SetScreenUpdating True
    PL_MsgBox "Error #" & Err.Number & vbCrLf & Err.Description, vbCritical, cRoutine
End Sub

Private Sub DeleteSecurityStampsFromMasters(ByVal pres As Presentation, ByVal slideWidth As Single)
    Dim des As Design
    Dim shp As Shape
    Dim masterObj As Object
    Dim layoutObj As Object
    Dim i As Long
    Dim defaultLineTop As Single
    defaultLineTop = Settings_GetDividerTop()

    m_bSecurityStampCanceled = False

    For Each des In pres.Designs
        DoEvents
        If PL_IsCancelRequested() Then
            m_bSecurityStampCanceled = True
            Exit Sub
        End If

        Set masterObj = des.SlideMaster
        If Not masterObj Is Nothing Then
            ' 1. Check SlideMaster shapes
            For i = masterObj.Shapes.Count To 1 Step -1
                DoEvents
                If PL_IsCancelRequested() Then
                    m_bSecurityStampCanceled = True
                    Exit Sub
                End If

                On Error Resume Next
                Set shp = masterObj.Shapes(i)
                If Not shp Is Nothing Then
                    If IsSecurityStampShape(shp, slideWidth, defaultLineTop) Then
                        shp.Delete
                    End If
                End If
                Err.Clear
                On Error GoTo 0
            Next i

            ' 2. Check Layout shapes
            For Each layoutObj In masterObj.CustomLayouts
                DoEvents
                If PL_IsCancelRequested() Then
                    m_bSecurityStampCanceled = True
                    Exit Sub
                End If

                For i = layoutObj.Shapes.Count To 1 Step -1
                    DoEvents
                    If PL_IsCancelRequested() Then
                        m_bSecurityStampCanceled = True
                        Exit Sub
                    End If

                    On Error Resume Next
                    Set shp = layoutObj.Shapes(i)
                    If Not shp Is Nothing Then
                        If IsSecurityStampShape(shp, slideWidth, defaultLineTop) Then
                            shp.Delete
                        End If
                    End If
                    Err.Clear
                    On Error GoTo 0
                Next i
            Next layoutObj
        End If
    Next des
End Sub

' Deletes the security stamp shapes on the slide. Each delete is isolated so a
' single undeletable shape cannot abort the run and leave the deck half-stripped.
Private Sub DeleteSecurityStamps(ByVal sld As Slide, ByVal slideWidth As Single)
    Dim i As Long
    Dim shp As Shape
    Dim lineTop As Single

    lineTop = TitleSeparatorTop(sld)

    For i = sld.Shapes.Count To 1 Step -1
        DoEvents
        If PL_IsCancelRequested() Then
            m_bSecurityStampCanceled = True
            Exit Sub
        End If

        On Error Resume Next
        Set shp = Nothing
        Set shp = sld.Shapes(i)
        If Not shp Is Nothing Then
            If IsSecurityStampShape(shp, slideWidth, lineTop) Then shp.Delete
        End If
        Err.Clear
        On Error GoTo 0
    Next i
End Sub

' Vertical reference for the stamp band: the PL Tools title separator line when
' the slide has one, otherwise the position AddSlideTitleLine would draw it at.
Private Function TitleSeparatorTop(ByVal sld As Slide) As Single
    Dim shp As Shape

    TitleSeparatorTop = Settings_GetDividerTop()

    On Error Resume Next
    For Each shp In sld.Shapes
        If StrComp(shp.Name, cSHAPE_TITLE_LINE, vbTextCompare) = 0 Then
            TitleSeparatorTop = shp.Top
            Exit For
        End If
    Next shp
    On Error GoTo 0
End Function

' True when the shape is a PL Tools security stamp.
'
' Name match uses the PL Tools prefix, because PowerPoint suffixes the name of a
' copied shape ("PL_Security_Stamp 3") and an exact match would miss those.
'
' Text match is only trusted inside the stamp band - fully above the title
' separator line and horizontally centred on the slide - so a user's own
' security text elsewhere on the slide is never deleted.
Private Function IsSecurityStampShape(ByVal shp As Shape, ByVal slideWidth As Single, _
                                      ByVal lineTop As Single) As Boolean
    On Error Resume Next

    If StrComp(Left$(shp.Name, Len(cSHAPE_SECURITY_STAMP)), cSHAPE_SECURITY_STAMP, vbTextCompare) = 0 Then
        IsSecurityStampShape = True
        Exit Function
    End If

    If Not IsInStampBand(shp, slideWidth, lineTop) Then Exit Function

    If shp.HasTextFrame = msoTrue Then
        If shp.TextFrame.HasText = msoTrue Then
            Dim txt As String
            txt = shp.TextFrame.TextRange.Text
            txt = Replace(txt, vbCrLf, " ")
            txt = Replace(txt, vbCr, " ")
            txt = Replace(txt, vbLf, " ")
            txt = Replace(txt, vbTab, " ")
            txt = Replace(txt, Chr(11), " ")
            txt = Trim$(txt)
            If StrComp(txt, TemplateSecurityStampText(), vbTextCompare) = 0 Or _
               StrComp(txt, cDEFAULT_SECURITY_STAMP, vbTextCompare) = 0 Then
                IsSecurityStampShape = True
            End If
        End If
    End If
End Function

' The band ApplySecurityLabel creates the stamp in: sitting entirely above the
' title separator line, and centred horizontally within a tolerance band.
' Anything that cannot report a usable position fails the test.
Private Function IsInStampBand(ByVal shp As Shape, ByVal slideWidth As Single, _
                               ByVal lineTop As Single) As Boolean
    Dim shapeTop As Single, shapeHeight As Single
    Dim shapeLeft As Single, shapeWidth As Single

    On Error Resume Next
    shapeTop = shp.Top
    shapeHeight = shp.Height
    shapeLeft = shp.Left
    shapeWidth = shp.Width
    If Err.Number <> 0 Then Exit Function
    On Error GoTo 0

    If slideWidth <= 0 Then Exit Function

    ' Above the title separator line.
    If shapeTop < 0 Then Exit Function
    If shapeTop + shapeHeight > lineTop + cSTAMP_BAND_TOLERANCE Then Exit Function

    ' Centred on the slide.
    If Abs((shapeLeft + shapeWidth / 2) - slideWidth / 2) > slideWidth * cSTAMP_CENTER_TOLERANCE_RATIO Then Exit Function

    IsInStampBand = True
End Function

' =====================================================================
' Apply Page Numbers
' =====================================================================
Public Sub ApplySectionPageNumbers(Optional ByVal pageMode As Long = cPAGE_MODE_WHOLE_SLIDES, _
                                   Optional ByVal showMessages As Boolean = True)
    Const cRoutine As String = "ApplySectionPageNumbers"
    On Error GoTo ErrHandler

    If Presentations.Count = 0 Then
        If showMessages Then PL_MsgBox "No presentation is currently open.", vbExclamation, "Error"
        Exit Sub
    End If

    Dim pres As Presentation
    Set pres = ActivePresentation
    Call PL_ResetCancelState

    If pageMode <> cPAGE_MODE_WHOLE_SLIDES And pageMode <> cPAGE_MODE_SECTION_SLIDE Then
        Err.Raise vbObjectError + 740, cRoutine, "Unknown page-number mode."
    End If

    Dim totalSlides As Long
    Dim skipFirstSlides As Long
    totalSlides = pres.Slides.Count
    skipFirstSlides = Settings_GetSkipFirstSlides()

    If skipFirstSlides >= totalSlides Then
        If showMessages Then
            PL_MsgBox "Skip First N Slides must be smaller than the total number of slides.", _
                      vbExclamation, "Page Numbers"
        End If
        Exit Sub
    End If

    Dim bHasExisting As Boolean
    bHasExisting = (CountFooterNumberTextBoxes(pres) > 0)
    If m_bFooterCleanupCanceled Then
        PL_ReportResult "Canceled", False
        If showMessages Then PL_MsgBox "Apply Page Numbers was canceled by the user.", vbInformation, "Canceled"
        Exit Sub
    End If

    ' Existing generated and recognizable manual page numbers are removed before recalculation.
    If bHasExisting And showMessages Then
        If PL_MsgBox("Existing page numbers will be removed and recreated. Continue?", _
                  vbQuestion + vbYesNo, "Update Page Numbers") <> vbYes Then
            Exit Sub
        End If
    End If

    PL_BeginUndoEntry
    PL_SetScreenUpdating False
    Call DeleteFooterNumberTextBoxes(pres)
    If m_bFooterCleanupCanceled Then
        PL_SetScreenUpdating True
        PL_ReportResult "Canceled", False
        If showMessages Then PL_MsgBox "Page numbers cleanup was canceled by the user.", vbInformation, "Canceled"
        Exit Sub
    End If

    Dim bCanceled As Boolean
    If pageMode = cPAGE_MODE_WHOLE_SLIDES Then
        bCanceled = ApplyWholeSlidesPageNumbers(pres, skipFirstSlides)
    Else
        bCanceled = ApplySectionSlidePageNumbers(pres, skipFirstSlides)
    End If

    PL_SetScreenUpdating True
    If bCanceled Then
        PL_ReportResult "Canceled", False
        If showMessages Then PL_MsgBox "Page numbers generation was canceled by the user.", vbInformation, "Canceled"
    Else
        PL_ReportResult "Pages applied"
        If showMessages Then PL_MsgBox "Page numbers applied successfully.", vbInformation, "Page Numbers"
    End If
    Exit Sub

ErrHandler:
    PL_SetScreenUpdating True
    If showMessages Then
        PL_MsgBox "Error #" & Err.Number & vbCrLf & Err.Description, vbCritical, cRoutine
    End If
End Sub

Private Function ApplyWholeSlidesPageNumbers(ByVal pres As Presentation, ByVal skipFirstSlides As Long) As Boolean
    Dim slideIndex As Long
    Dim numberedTotal As Long
    numberedTotal = pres.Slides.Count - skipFirstSlides

    For slideIndex = skipFirstSlides + 1 To pres.Slides.Count
        DoEvents
        If PL_IsCancelRequested() Then
            ApplyWholeSlidesPageNumbers = True
            Exit Function
        End If
        AddPageNumShape pres.Slides(slideIndex), _
                        FormatPageNumber(slideIndex - skipFirstSlides, numberedTotal)
    Next slideIndex
End Function

Private Function FormatPageNumber(ByVal current As Long, ByVal total As Long) As String
    Dim fmt As Long
    fmt = Settings_GetPageNumberFormat()
    
    Select Case fmt
        Case 1
            FormatPageNumber = CStr(current) & " / " & CStr(total)
        Case 2
            FormatPageNumber = "- " & CStr(current) & " -"
        Case 3
            FormatPageNumber = "Page " & CStr(current) & " of " & CStr(total)
        Case 4
            FormatPageNumber = CStr(current)
        Case Else
            FormatPageNumber = CStr(current) & " / " & CStr(total)
    End Select
End Function

Private Function ApplySectionSlidePageNumbers(ByVal pres As Presentation, ByVal skipFirstSlides As Long) As Boolean
    Dim sectionCount As Long
    sectionCount = pres.SectionProperties.Count

    If sectionCount = 0 Then
        Dim unsectionedSlideIndex As Long
        Dim unsectionedTotal As Long
        unsectionedTotal = pres.Slides.Count - skipFirstSlides
        For unsectionedSlideIndex = skipFirstSlides + 1 To pres.Slides.Count
            DoEvents
            If PL_IsCancelRequested() Then
                ApplySectionSlidePageNumbers = True
                Exit Function
            End If
            AddPageNumShape pres.Slides(unsectionedSlideIndex), _
                            FormatPageNumber(unsectionedSlideIndex - skipFirstSlides, unsectionedTotal)
        Next unsectionedSlideIndex
        Exit Function
    End If

    Dim sectionIndex As Long
    Dim appendixPageNumber As Long
    Dim previousAppendixKind As String
    Dim normalGroupPageNumber As Long
    Dim normalGroupTotal As Long
    Dim previousNormalGroupKey As String

    For sectionIndex = 1 To sectionCount
        Dim sectionName As String
        Dim isAppendix As Boolean
        Dim firstSlideIndex As Long
        Dim slidesInSection As Long
        Dim slideOffset As Long
        Dim appendixKind As String
        Dim normalGroupKey As String

        sectionName = Trim$(pres.SectionProperties.Name(sectionIndex))
        appendixKind = GetAppendixSectionKind(sectionName)
        isAppendix = IsAppendixSectionName(sectionName)
        firstSlideIndex = pres.SectionProperties.FirstSlide(sectionIndex)
        slidesInSection = pres.SectionProperties.SlidesCount(sectionIndex)

        If isAppendix Then
            If StrComp(appendixKind, previousAppendixKind, vbBinaryCompare) <> 0 Then
                appendixPageNumber = 0
            End If
            normalGroupPageNumber = 0
            normalGroupTotal = 0
            previousNormalGroupKey = ""
        Else
            appendixPageNumber = 0
            normalGroupKey = GetNormalSectionGroupKey(sectionName)
            If normalGroupKey = "" Or _
               StrComp(normalGroupKey, previousNormalGroupKey, vbBinaryCompare) <> 0 Then
                normalGroupPageNumber = 0
                normalGroupTotal = CountContiguousNormalGroupIncludedSlides( _
                                   pres, sectionIndex, skipFirstSlides, normalGroupKey)
            End If
        End If

        For slideOffset = 0 To slidesInSection - 1
            Dim currentSlideIndex As Long
            currentSlideIndex = firstSlideIndex + slideOffset

            If currentSlideIndex > skipFirstSlides Then
                DoEvents
                If PL_IsCancelRequested() Then
                    ApplySectionSlidePageNumbers = True
                    Exit Function
                End If
                If isAppendix Then
                    appendixPageNumber = appendixPageNumber + 1
                    AddPageNumShape pres.Slides(currentSlideIndex), _
                                    GetAppendixPageNumberText(sectionName, appendixPageNumber)
                Else
                    normalGroupPageNumber = normalGroupPageNumber + 1
                    ' CStr(normalGroupPageNumber) & " / " & CStr(normalGroupTotal)
                    AddPageNumShape pres.Slides(currentSlideIndex), _
                                    FormatPageNumber(normalGroupPageNumber, normalGroupTotal)
                End If
            End If
        Next slideOffset

        previousAppendixKind = appendixKind
        If Not isAppendix Then previousNormalGroupKey = normalGroupKey
    Next sectionIndex
End Function

Private Function IsAppendixSectionName(ByVal sectionName As String) As Boolean
    IsAppendixSectionName = (GetAppendixSectionKind(sectionName) <> "")
End Function

Private Function GetAppendixSectionKind(ByVal sectionName As String) As String
    sectionName = Trim$(sectionName)
    If StartsWithText(sectionName, "App_") Then
        GetAppendixSectionKind = "App"
    ElseIf StartsWithText(sectionName, GetKoreanAppendixPrefix()) Then
        GetAppendixSectionKind = "Korean"
    End If
End Function

Private Function GetNormalSectionGroupKey(ByVal sectionName As String) As String
    Dim separatorPos As Long
    Dim keyText As String

    sectionName = Trim$(sectionName)
    separatorPos = InStr(sectionName, "_")
    If separatorPos <= 1 Then Exit Function

    keyText = Left$(sectionName, separatorPos - 1)
    If IsDigitsOnly(keyText) Then GetNormalSectionGroupKey = keyText
End Function

Private Function CountContiguousNormalGroupIncludedSlides(ByVal pres As Presentation, _
                                                          ByVal startSectionIndex As Long, _
                                                          ByVal skipFirstSlides As Long, _
                                                          ByVal normalGroupKey As String) As Long
    Dim candidateIndex As Long

    If normalGroupKey = "" Then
        CountContiguousNormalGroupIncludedSlides = CountIncludedSlidesInSection( _
                                                    pres.SectionProperties.FirstSlide(startSectionIndex), _
                                                    pres.SectionProperties.SlidesCount(startSectionIndex), _
                                                    skipFirstSlides)
        Exit Function
    End If

    For candidateIndex = startSectionIndex To pres.SectionProperties.Count
        Dim candidateName As String
        candidateName = Trim$(pres.SectionProperties.Name(candidateIndex))
        If IsAppendixSectionName(candidateName) Then Exit For
        If StrComp(GetNormalSectionGroupKey(candidateName), normalGroupKey, vbBinaryCompare) <> 0 Then Exit For

        CountContiguousNormalGroupIncludedSlides = CountContiguousNormalGroupIncludedSlides + _
            CountIncludedSlidesInSection(pres.SectionProperties.FirstSlide(candidateIndex), _
                                         pres.SectionProperties.SlidesCount(candidateIndex), _
                                         skipFirstSlides)
    Next candidateIndex
End Function

Private Function CountIncludedSlidesInSection(ByVal firstSlideIndex As Long, _
                                              ByVal slidesInSection As Long, _
                                              ByVal skipFirstSlides As Long) As Long
    Dim firstIncludedSlideIndex As Long
    Dim lastSlideIndex As Long

    lastSlideIndex = firstSlideIndex + slidesInSection - 1
    firstIncludedSlideIndex = firstSlideIndex
    If firstIncludedSlideIndex <= skipFirstSlides Then firstIncludedSlideIndex = skipFirstSlides + 1

    CountIncludedSlidesInSection = lastSlideIndex - firstIncludedSlideIndex + 1
    If CountIncludedSlidesInSection < 0 Then CountIncludedSlidesInSection = 0
End Function

Private Function GetAppendixPageNumberText(ByVal sectionName As String, _
                                           ByVal pageNumber As Long) As String
    If StartsWithText(Trim$(sectionName), GetKoreanAppendixPrefix()) Then
        GetAppendixPageNumberText = GetKoreanAppendixPrefix() & CStr(pageNumber)
    Else
        GetAppendixPageNumberText = "App" & CStr(pageNumber)
    End If
End Function

Public Sub ClearFooterNumberTextBoxes()
    Const cRoutine As String = "ClearFooterNumberTextBoxes"
    On Error GoTo ErrHandler

    If Presentations.Count = 0 Then
        PL_MsgBox "No presentation is currently open.", vbExclamation, "Error"
        Exit Sub
    End If

    Dim pres As Presentation
    Set pres = ActivePresentation
    Call PL_ResetCancelState

    Dim targetCount As Long
    targetCount = CountFooterNumberTextBoxes(pres)
    If m_bFooterCleanupCanceled Then
        PL_ReportResult "Canceled", False
        PL_MsgBox "Clear Footer Numbers was canceled by the user.", vbInformation, "Canceled"
        Exit Sub
    End If

    If targetCount = 0 Then
        PL_MsgBox "No bottom-center page number text boxes were found.", vbInformation, "Clear Footer Numbers"
        Exit Sub
    End If

    If PL_MsgBox("This will remove bottom-center text boxes that look like page numbers." & vbCrLf & _
              "To protect against accidental deletion, the current version will be saved before continuing." & vbCrLf & vbCrLf & _
              "Continue?", vbQuestion + vbYesNo, "Clear Footer Numbers") <> vbYes Then
        Exit Sub
    End If

    If Not SavePresentationBeforeCleanup(pres) Then
        Exit Sub
    End If

    Dim removedCount As Long
    PL_BeginUndoEntry
    PL_SetScreenUpdating False
    removedCount = DeleteFooterNumberTextBoxes(pres)
    PL_SetScreenUpdating True

    If m_bFooterCleanupCanceled Then
        PL_ReportResult "Canceled", False
        PL_MsgBox "Clear Footer Numbers was canceled by the user." & vbCrLf & _
                  removedCount & " box(es) were removed.", vbInformation, "Canceled"
    Else
        PL_ReportResult "Footer cleared"
        PL_MsgBox "Footer page number boxes removed: " & CStr(removedCount), vbInformation, "Clear Footer Numbers"
    End If
    Exit Sub

ErrHandler:
    PL_SetScreenUpdating True
    PL_MsgBox "Error #" & Err.Number & vbCrLf & Err.Description, vbCritical, cRoutine
End Sub

Private Function StartsWithText(ByVal sourceText As String, ByVal prefixText As String) As Boolean
    If Len(sourceText) < Len(prefixText) Then
        StartsWithText = False
    Else
        StartsWithText = (StrComp(Left$(sourceText, Len(prefixText)), prefixText, vbTextCompare) = 0)
    End If
End Function

Private Function GetKoreanAppendixPrefix() As String
    GetKoreanAppendixPrefix = ChrW$(&HC720) & ChrW$(&HCCA8)
End Function

Private Sub AddPageNumShape(sld As Slide, pageText As String)
    Dim shp As Shape
    Dim pres As Presentation
    Set pres = sld.Parent

    Dim sldWidth As Single, sldHeight As Single
    sldWidth = pres.PageSetup.SlideWidth
    sldHeight = pres.PageSetup.SlideHeight

    Dim boxWidth As Single, boxHeight As Single
    boxWidth = 100
    boxHeight = 15

    ' Position: Bottom Center (Y = sldHeight - boxHeight)
    Set shp = sld.Shapes.AddTextbox(msoTextOrientationHorizontal, (sldWidth - boxWidth) / 2, sldHeight - boxHeight -5, boxWidth, boxHeight)
    shp.Name = cSHAPE_SECTION_PAGE_NUM

    ' Set vertical anchor to bottom to ensure text is flush with slide bottom
    shp.TextFrame.VerticalAnchor = msoAnchorBottom

    With shp.TextFrame.TextRange
        .Text = pageText
        .Font.Size = 10
        .Font.Color.RGB = RGB(0, 0, 0)
        .ParagraphFormat.Alignment = ppAlignCenter
        ' English glyphs use the English font; CJK prefixes use the Korean font.
        .Font.Name = TemplateEnglishFont()
        .Font.NameAscii = TemplateEnglishFont()
        .Font.NameFarEast = TemplateKoreanFont()
    End With

    ' Remove margins to ensure perfect centering
    shp.TextFrame.MarginBottom = 0
    shp.TextFrame.MarginLeft = 0
    shp.TextFrame.MarginRight = 0
    shp.TextFrame.MarginTop = 0
End Sub

' True when the shape name belongs to a PL Tools decoration. PowerPoint suffixes
' the name of a copied shape ("PL_Section_PageNum 2"), so match on the prefix.
Private Function IsPLToolsShapeName(ByVal shapeName As String) As Boolean
    Dim names As Variant
    Dim i As Long

    names = Array(cSHAPE_TITLE_LINE, cSHAPE_TITLE_TEXT, cSHAPE_SECURITY_STAMP, cSHAPE_SECTION_PAGE_NUM)
    For i = LBound(names) To UBound(names)
        If StrComp(Left$(shapeName, Len(names(i))), CStr(names(i)), vbTextCompare) = 0 Then
            IsPLToolsShapeName = True
            Exit Function
        End If
    Next i
End Function

Private Function CountFooterNumberTextBoxes(ByVal pres As Presentation) As Long
    Dim sld As Slide
    Dim shp As Shape
    Dim slideWidth As Single
    Dim slideHeight As Single

    m_bFooterCleanupCanceled = False
    slideWidth = pres.PageSetup.SlideWidth
    slideHeight = pres.PageSetup.SlideHeight

    For Each sld In pres.Slides
        DoEvents
        If PL_IsCancelRequested() Then
            m_bFooterCleanupCanceled = True
            Exit Function
        End If
        For Each shp In sld.Shapes
            DoEvents
            If PL_IsCancelRequested() Then
                m_bFooterCleanupCanceled = True
                Exit Function
            End If
            If IsFooterNumberTextBox(shp, slideWidth, slideHeight) Then
                CountFooterNumberTextBoxes = CountFooterNumberTextBoxes + 1
            End If
        Next shp
    Next sld
End Function

Private Function DeleteFooterNumberTextBoxes(ByVal pres As Presentation) As Long
    Dim sld As Slide
    Dim i As Long
    Dim slideWidth As Single
    Dim slideHeight As Single

    m_bFooterCleanupCanceled = False
    slideWidth = pres.PageSetup.SlideWidth
    slideHeight = pres.PageSetup.SlideHeight

    For Each sld In pres.Slides
        DoEvents
        If PL_IsCancelRequested() Then
            m_bFooterCleanupCanceled = True
            Exit Function
        End If
        For i = sld.Shapes.Count To 1 Step -1
            If IsFooterNumberTextBox(sld.Shapes(i), slideWidth, slideHeight) Then
                sld.Shapes(i).Delete
                DeleteFooterNumberTextBoxes = DeleteFooterNumberTextBoxes + 1
            End If
        Next i
    Next sld
End Function

Private Function IsFooterNumberTextBox(ByVal shp As Shape, ByVal slideWidth As Single, _
                                       ByVal slideHeight As Single) As Boolean
    If shp.Type <> msoTextBox Then Exit Function
    If StartsWithText(shp.Name, cSHAPE_SECTION_PAGE_NUM) Then
        IsFooterNumberTextBox = True
        Exit Function
    End If
    If shp.HasTextFrame <> msoTrue Then Exit Function
    If shp.TextFrame.HasText <> msoTrue Then Exit Function
    If Not IsBottomCenterShape(shp, slideWidth, slideHeight) Then Exit Function
    If Not IsManualPageNumberText(shp.TextFrame.TextRange.Text) Then Exit Function

    IsFooterNumberTextBox = True
End Function

Private Function IsBottomCenterShape(ByVal shp As Shape, ByVal slideWidth As Single, _
                                     ByVal slideHeight As Single) As Boolean
    Dim centerX As Single
    Dim centerY As Single

    centerX = shp.Left + (shp.Width / 2)
    centerY = shp.Top + (shp.Height / 2)

    IsBottomCenterShape = (centerY >= (slideHeight * 0.9)) And _
                          (Abs(centerX - (slideWidth / 2)) <= (slideWidth * 0.15))
End Function

Private Function IsManualPageNumberText(ByVal rawText As String) As Boolean
    Dim textValue As String
    textValue = NormalizeFooterNumberText(rawText)

    If InStr(textValue, vbLf) > 0 Then Exit Function
    If Len(textValue) = 0 Then Exit Function
    If Len(textValue) > 20 Then Exit Function

    IsManualPageNumberText = IsSlashPageNumberText(textValue) Or _
                             IsKoreanAppendixNumberText(textValue) Or _
                             IsAppPageNumberText(textValue) Or _
                             IsHyphenPageNumberText(textValue) Or _
                             IsSinglePageNumberText(textValue)
End Function

Private Function NormalizeFooterNumberText(ByVal rawText As String) As String
    Dim textValue As String
    textValue = Replace(rawText, vbCrLf, vbLf)
    textValue = Replace(textValue, vbCr, vbLf)
    textValue = Replace(textValue, ChrW$(160), " ")
    textValue = Trim$(textValue)

    Do While Len(textValue) > 0 And Left$(textValue, 1) = vbLf
        textValue = Trim$(Mid$(textValue, 2))
    Loop

    Do While Len(textValue) > 0 And Right$(textValue, 1) = vbLf
        textValue = Trim$(Left$(textValue, Len(textValue) - 1))
    Loop

    NormalizeFooterNumberText = CollapseSpaces(textValue)
End Function

Private Function CollapseSpaces(ByVal sourceText As String) As String
    Dim textValue As String
    textValue = Replace(sourceText, vbTab, " ")

    Do While InStr(textValue, "  ") > 0
        textValue = Replace(textValue, "  ", " ")
    Loop

    CollapseSpaces = Trim$(textValue)
End Function

Private Function RemoveSpaces(ByVal sourceText As String) As String
    Dim textValue As String
    textValue = Replace(sourceText, " ", "")
    textValue = Replace(textValue, vbTab, "")

    RemoveSpaces = textValue
End Function

Private Function IsSlashPageNumberText(ByVal sourceText As String) As Boolean
    Dim compactText As String
    Dim slashPos As Long

    compactText = RemoveSpaces(sourceText)
    slashPos = InStr(compactText, "/")

    If slashPos <= 1 Then Exit Function
    If slashPos >= Len(compactText) Then Exit Function
    If InStr(slashPos + 1, compactText, "/") > 0 Then Exit Function

    IsSlashPageNumberText = IsDigitsOnly(Left$(compactText, slashPos - 1)) And _
                            IsDigitsOnly(Mid$(compactText, slashPos + 1))
End Function

Private Function IsKoreanAppendixNumberText(ByVal sourceText As String) As Boolean
    Dim compactText As String
    Dim prefixText As String
    Dim numberText As String

    compactText = RemoveSpaces(sourceText)
    prefixText = GetKoreanAppendixPrefix()

    If Not StartsWithText(compactText, prefixText) Then Exit Function

    numberText = Mid$(compactText, Len(prefixText) + 1)
    IsKoreanAppendixNumberText = IsDigitsOnly(numberText)
End Function

Private Function IsAppPageNumberText(ByVal sourceText As String) As Boolean
    Dim compactText As String
    Dim numberText As String

    compactText = LCase$(RemoveSpaces(sourceText))

    If StartsWithText(compactText, "appendix.") Then
        numberText = Mid$(compactText, 10)
    ElseIf StartsWithText(compactText, "appendix") Then
        numberText = Mid$(compactText, 9)
    ElseIf StartsWithText(compactText, "app.") Then
        numberText = Mid$(compactText, 5)
    ElseIf StartsWithText(compactText, "app-") Or StartsWithText(compactText, "app_") Then
        numberText = Mid$(compactText, 5)
    ElseIf StartsWithText(compactText, "app") Then
        numberText = Mid$(compactText, 4)
    Else
        Exit Function
    End If

    ' Trim any trailing or leading symbols like '.', '-', '_'
    Do While Len(numberText) > 0 And (Left$(numberText, 1) = "." Or Left$(numberText, 1) = "-" Or Left$(numberText, 1) = "_")
        numberText = Mid$(numberText, 2)
    Loop

    IsAppPageNumberText = IsDigitsOnly(numberText)
End Function

Private Function IsHyphenPageNumberText(ByVal sourceText As String) As Boolean
    Dim compactText As String
    Dim coreText As String

    compactText = RemoveSpaces(sourceText)
    ' Normalize Unicode dashes (en dash, em dash, minus sign) to standard hyphen
    compactText = Replace(compactText, ChrW$(8211), "-")
    compactText = Replace(compactText, ChrW$(8212), "-")
    compactText = Replace(compactText, ChrW$(8722), "-")

    If Len(compactText) < 3 Then Exit Function
    If Left$(compactText, 1) <> "-" Or Right$(compactText, 1) <> "-" Then Exit Function

    coreText = Mid$(compactText, 2, Len(compactText) - 2)
    ' Reject multiple dashes inside (e.g. "--" or "-1-2-")
    If InStr(coreText, "-") > 0 Then Exit Function

    ' Allow 1 to 3 digits inside hyphens (e.g. "- 1 -", "- 12 -", "- 120 -")
    If Len(coreText) >= 1 And Len(coreText) <= 3 Then
        If IsDigitsOnly(coreText) Then
            ' Reject 0, 00, 000 (page numbers are 1-based positive integers)
            If CLng(coreText) >= 1 Then
                IsHyphenPageNumberText = True
            End If
        End If
    End If
End Function

Private Function IsSinglePageNumberText(ByVal sourceText As String) As Boolean
    Dim trimmedText As String
    trimmedText = Trim$(sourceText)

    ' Reject internal spaces (e.g. "1 2" or "10 20")
    If InStr(trimmedText, " ") > 0 Then Exit Function

    ' Only 1 to 3 digits (1 to 999). Restricting to <= 3 digits ensures that 4-digit years
    ' (e.g. "2026") or long IDs positioned near the bottom are never accidentally deleted.
    If Len(trimmedText) >= 1 And Len(trimmedText) <= 3 Then
        If IsDigitsOnly(trimmedText) Then
            ' Reject 0, 00, 000 (page numbers are 1-based positive integers)
            If CLng(trimmedText) >= 1 Then
                IsSinglePageNumberText = True
            End If
        End If
    End If
End Function

Private Function IsDigitsOnly(ByVal sourceText As String) As Boolean
    Dim i As Long
    Dim charValue As String

    If Len(sourceText) = 0 Then Exit Function

    For i = 1 To Len(sourceText)
        charValue = Mid$(sourceText, i, 1)
        If charValue < "0" Or charValue > "9" Then Exit Function
    Next i

    IsDigitsOnly = True
End Function

Private Function SavePresentationBeforeCleanup(ByVal pres As Presentation) As Boolean
    On Error GoTo ErrHandler

    If Len(pres.Path) = 0 Then
        PL_MsgBox "This presentation has not been saved yet. Please save it first, then run Clear Footer Numbers again.", _
               vbExclamation, "Save Required"
        SavePresentationBeforeCleanup = False
        Exit Function
    End If

    pres.Save
    SavePresentationBeforeCleanup = True
    Exit Function

ErrHandler:
    PL_MsgBox "Could not save the current presentation. No footer numbers were removed." & vbCrLf & _
           Err.Description, vbExclamation, "Save Failed"
    SavePresentationBeforeCleanup = False
End Function

' Saves the current state and writes a sibling backup copy before the
' Clear Content Below Divider operation performs any destructive deletion.
Private Function CreateBackupCopyBeforeClear(ByVal pres As Presentation, ByRef backupPath As String) As Boolean
    Const cRoutine As String = "CreateBackupCopyBeforeClear"
    Const cMAX_ATTEMPTS As Long = 100
    Dim dotPosition As Long
    Dim baseName As String
    Dim extensionName As String
    Dim candidatePath As String
    Dim attempt As Long

    On Error GoTo ErrHandler

    If Len(pres.Path) = 0 Then
        PL_MsgBox "This presentation has not been saved yet. Save it first so PL Tools can create a backup copy before deleting shapes.", _
               vbExclamation, "Save Required"
        Exit Function
    End If

    ' Ensure the backup includes the latest user changes.
    pres.Save

    dotPosition = InStrRev(pres.Name, ".")
    If dotPosition <= 1 Then
        Err.Raise vbObjectError + 730, cRoutine, "The presentation file name has no usable extension."
    End If

    baseName = Left$(pres.Name, dotPosition - 1)
    extensionName = Mid$(pres.Name, dotPosition)

    For attempt = 0 To cMAX_ATTEMPTS
        If attempt = 0 Then
            candidatePath = pres.Path & "\" & baseName & "_BeforeClearBelowTitleLine_" & _
                            Format$(Now, "yyyymmdd_hhnnss") & extensionName
        Else
            candidatePath = pres.Path & "\" & baseName & "_BeforeClearBelowTitleLine_" & _
                            Format$(Now, "yyyymmdd_hhnnss") & "_" & Format$(attempt, "00") & extensionName
        End If

        If Dir$(candidatePath) = "" Then
            pres.SaveCopyAs candidatePath
            backupPath = candidatePath
            CreateBackupCopyBeforeClear = True
            Exit Function
        End If
    Next attempt

    Err.Raise vbObjectError + 731, cRoutine, "Could not choose a unique backup file name."
    Exit Function

ErrHandler:
    PL_MsgBox "Could not create a backup copy. No shapes were removed." & vbCrLf & _
           Err.Description, vbExclamation, "Backup Failed"
    CreateBackupCopyBeforeClear = False
End Function

' True when the slide has a PL Tools title box whose text could be read; that
' text (possibly empty, if the user cleared it) is returned in titleText.
Private Function TryGetTitleText(ByVal sld As Slide, ByRef titleText As String) As Boolean
    Dim s As String
    titleText = ""
    On Error Resume Next
    s = sld.Shapes(cSHAPE_TITLE_TEXT).TextFrame.TextRange.Text
    If Err.Number = 0 Then
        titleText = s
        TryGetTitleText = True
    End If
    Err.Clear
    On Error GoTo 0
End Function

Private Sub DeleteShapeIfExists(ByVal sld As Slide, ByVal shapeName As String)
    On Error Resume Next
    sld.Shapes(shapeName).Delete
    On Error GoTo 0
End Sub

' =====================================================================
' Clear Content Below Title Separator Line
' =====================================================================
Public Sub ClearBelowTitleLine()
    Const cRoutine As String = "ClearBelowTitleLine"
    On Error GoTo ErrHandler

    If Presentations.Count = 0 Then
        PL_MsgBox "No presentation is currently open.", vbExclamation, "Error"
        Exit Sub
    End If

    Dim pres As Presentation
    Set pres = ActivePresentation

    If pres.Slides.Count = 0 Then
        PL_MsgBox "This presentation has no slides.", vbExclamation, "Error"
        Exit Sub
    End If

    ' Smart Scope: check if user has EXPLICITLY selected slides
    ' In Normal view, Selection.SlideRange returns the active slide even when
    ' Selection.Type is ppSelectionNone or ppSelectionShapes.
    ' Only narrow scope when the selection type is explicitly ppSelectionSlides
    ' (thumbnails pane or sorter) and fewer than all slides are selected.
    Dim isExplicitSlideSelection As Boolean
    isExplicitSlideSelection = False

    Dim selectedRange As SlideRange
    On Error Resume Next
    If Not ActiveWindow Is Nothing Then
        If Not ActiveWindow.Selection Is Nothing Then
            If ActiveWindow.Selection.Type = ppSelectionSlides Then
                isExplicitSlideSelection = True
            ElseIf ActiveWindow.ViewType = ppViewSlideSorter Then
                isExplicitSlideSelection = True
            End If
            If isExplicitSlideSelection Then
                Set selectedRange = ActiveWindow.Selection.SlideRange
            End If
        End If
    End If
    On Error GoTo ErrHandler

    Dim isSelectedScope As Boolean
    Dim targetSlides As Collection
    Set targetSlides = New Collection
    Dim sld As Slide

    If isExplicitSlideSelection And (Not selectedRange Is Nothing) Then
        If selectedRange.Count > 0 And selectedRange.Count < pres.Slides.Count Then
            isSelectedScope = True
            For Each sld In selectedRange
                targetSlides.Add sld
            Next sld
        End If
    End If

    If Not isSelectedScope Then
        For Each sld In pres.Slides
            targetSlides.Add sld
        Next sld
    End If

    Dim targetShapesCount As Long
    Dim targetSlidesCount As Long
    Dim skippedSlidesCount As Long
    Dim cutoffY As Single
    Dim i As Long
    Dim backupPath As String

    targetShapesCount = 0
    targetSlidesCount = 0
    skippedSlidesCount = 0

    ' Pre-scan
    Dim bPreScanCanceled As Boolean
    bPreScanCanceled = False

    For Each sld In targetSlides
        DoEvents
        If PL_IsCancelRequested() Then
            bPreScanCanceled = True
            Exit For
        End If
        cutoffY = FindTitleSeparatorY(sld)
        If cutoffY <> -1 Then
            Dim slideTargets As Long
            slideTargets = 0
            For i = 1 To sld.Shapes.Count
                DoEvents
                If PL_IsCancelRequested() Then
                    bPreScanCanceled = True
                    Exit For
                End If
                If IsClearableShapeBelowY(sld.Shapes(i), cutoffY) Then
                    targetShapesCount = targetShapesCount + 1
                    slideTargets = slideTargets + 1
                End If
            Next i
            If bPreScanCanceled Then Exit For
            ' Slides counted in the messages are those with something to delete.
            If slideTargets > 0 Then targetSlidesCount = targetSlidesCount + 1
        Else
            skippedSlidesCount = skippedSlidesCount + 1
        End If
    Next sld

    If bPreScanCanceled Then
        PL_ReportResult "Canceled", False
        PL_MsgBox "Clear Content Below Divider was canceled by the user.", vbInformation, "Canceled"
        Exit Sub
    End If

    If targetShapesCount = 0 Then
        Dim noShapeMsg As String
        If isSelectedScope Then
            noShapeMsg = "No removable shapes were found below a PL Tools title divider on the selected slide(s)."
        Else
            noShapeMsg = "No removable shapes were found below a PL Tools title divider in this presentation."
        End If
        PL_MsgBox noShapeMsg & vbCrLf & vbCrLf & _
               "This tool only considers direct slide shapes on slides that contain a PL Tools title divider.", _
               vbInformation, "Clear Content Below Divider"
        Exit Sub
    End If

    Dim scopeMsg As String
    If isSelectedScope Then
        scopeMsg = targetShapesCount & " shape(s) on " & targetSlidesCount & " selected slide(s) will be deleted."
    Else
        scopeMsg = targetShapesCount & " shape(s) on " & targetSlidesCount & " slide(s) in the entire presentation will be deleted."
    End If

    Dim msg As String
    msg = scopeMsg & vbCrLf & vbCrLf
    msg = msg & "Scope: only direct slide shapes below a PL Tools title divider are included." & vbCrLf
    msg = msg & "Layout text boxes there (title, subtitle) are deleted too. PL Tools title, stamp, page number, date and footer are kept." & vbCrLf
    If skippedSlidesCount > 0 Then
        msg = msg & "(" & skippedSlidesCount & " slide(s) skipped - no PL Tools title divider found.)" & vbCrLf & vbCrLf
    Else
        msg = msg & vbCrLf
    End If
    msg = msg & "The current presentation will be saved and a backup copy will be created beside it before deletion. Continue?"

    If PL_MsgBox(msg, vbQuestion + vbYesNo, "Clear Content Below Divider") <> vbYes Then
        Exit Sub
    End If

    If Not CreateBackupCopyBeforeClear(pres, backupPath) Then
        Exit Sub
    End If

    Dim removedCount As Long
    removedCount = 0
    Dim bCanceled As Boolean

    Call PL_ResetCancelState
    PL_BeginUndoEntry
    PL_SetScreenUpdating False
    For Each sld In targetSlides
        DoEvents
        If PL_IsCancelRequested() Then
            bCanceled = True
            Exit For
        End If

        cutoffY = FindTitleSeparatorY(sld)
        If cutoffY <> -1 Then
            removedCount = removedCount + DeleteShapesBelowY(sld, cutoffY, bCanceled)
            If bCanceled Then Exit For
        End If
    Next sld
    PL_SetScreenUpdating True

    If bCanceled Then
        PL_ReportResult "Canceled", False
        PL_MsgBox "Clear Content Below Divider was canceled by the user." & vbCrLf & _
                  removedCount & " shape(s) were removed before cancellation." & vbCrLf & vbCrLf & _
                  "A pre-change backup copy is available at:" & vbCrLf & backupPath, vbInformation, "Canceled"
    Else
        PL_MsgBox removedCount & " shape(s) removed from " & targetSlidesCount & " slide(s)." & vbCrLf & vbCrLf & _
               "Backup copy:" & vbCrLf & backupPath, vbInformation, "Clear Content Below Divider"
    End If
    Exit Sub

ErrHandler:
    PL_SetScreenUpdating True
    Dim errorMessage As String
    errorMessage = "Error #" & Err.Number & vbCrLf & Err.Description
    If backupPath <> "" Then
        errorMessage = errorMessage & vbCrLf & vbCrLf & "A pre-change backup copy is available at:" & vbCrLf & backupPath
    End If
    PL_MsgBox errorMessage, vbCritical, cRoutine
End Sub

Private Function FindTitleSeparatorY(sld As Slide) As Single
    Dim pres As Presentation
    Dim sldWidth As Single
    Dim sldHeight As Single
    Dim shp As Shape
    Dim maxAllowedTop As Single

    ' Destructive cleanup intentionally trusts only a line created by PL Tools
    ' on this slide. Do not infer a separator from layout or master shapes.
    FindTitleSeparatorY = -1
    On Error GoTo SafeExit

    Set pres = sld.Parent
    sldWidth = pres.PageSetup.SlideWidth
    sldHeight = pres.PageSetup.SlideHeight
    Set shp = sld.Shapes(cSHAPE_TITLE_LINE)

    If shp.Type <> msoLine Then Exit Function
    If shp.Width < (sldWidth * 0.95) Then Exit Function

    ' Upper bound for a PL Tools divider: the highest position the Divider
    ' Position setting allows (150 pt) plus slack, or 30% of the slide height.
    ' It does not depend on the current setting, so slides made before the
    ' setting changed are still found.
    maxAllowedTop = 156!
    If maxAllowedTop < (sldHeight * 0.3!) Then maxAllowedTop = (sldHeight * 0.3!)
    If shp.Top > maxAllowedTop Then Exit Function
    If shp.Height > 6 Then Exit Function

    FindTitleSeparatorY = shp.Top + shp.Height
    Exit Function

SafeExit:
    FindTitleSeparatorY = -1
End Function

Private Function DeleteShapesBelowY(sld As Slide, cutoffY As Single, Optional ByRef bCanceled As Boolean = False) As Long
    Dim i As Long
    Dim count As Long
    count = 0

    ' Deleting a placeholder that holds text (a cover title, say) leaves an
    ' empty placeholder in its place, as pressing Delete once does by hand.
    ' Later passes remove those; only the first pass counts shapes, so the
    ' total matches what the confirmation listed.
    Dim pass As Long
    Dim deletedThisPass As Long
    For pass = 1 To 3
        deletedThisPass = 0
        For i = sld.Shapes.Count To 1 Step -1
            DoEvents
            If PL_IsCancelRequested() Then
                bCanceled = True
                Exit For
            End If
            If IsClearableShapeBelowY(sld.Shapes(i), cutoffY) Then
                sld.Shapes(i).Delete
                deletedThisPass = deletedThisPass + 1
                If pass = 1 Then count = count + 1
            End If
        Next i
        If bCanceled Or deletedThisPass = 0 Then Exit For
    Next pass

    DeleteShapesBelowY = count
End Function

Private Function IsClearableShapeBelowY(ByVal shp As Shape, ByVal cutoffY As Single) As Boolean
    If shp.Top < cutoffY Then Exit Function

    If IsPLToolsShapeName(shp.Name) Then Exit Function

    ' Layout text boxes left below the divider (title, subtitle, body) go too:
    ' with a PL Tools title they are leftovers. Slide number, date, footer and
    ' header placeholders stay.
    If shp.Type = msoPlaceholder Then
        Dim phType As Long
        phType = -1
        On Error Resume Next
        phType = shp.PlaceholderFormat.Type
        On Error GoTo 0
        Select Case phType
            Case ppPlaceholderSlideNumber, ppPlaceholderDate, ppPlaceholderFooter, ppPlaceholderHeader, -1
                Exit Function
        End Select
    End If

    IsClearableShapeBelowY = True
End Function
