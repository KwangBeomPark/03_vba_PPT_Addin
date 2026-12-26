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

' Notes box (Manual > Add Notes Box): a frame and one row per badge, each row a
' copy of the badge and a text box for its description, left ungrouped (each
' part can be clicked and edited directly). A box that is already a group (made
' by 1.6.0, or grouped by hand) stays a group. Parts carry the PL_NOTES tag
' (group, frame, badge, text); a row's badge and text box share the
' PL_NOTES_ROW tag. The look is fixed on purpose (no settings).
Private Const cNOTES_TAG As String = "PL_NOTES"
Private Const cNOTES_ROW_TAG As String = "PL_NOTES_ROW"
Private Const cNOTES_GROUP_NAME As String = "PL_NotesBox"
' On the badge copy of a row kept by Renumber Badges after its badge was deleted.
Private Const cNOTES_KEPT_LABEL As String = "?"
Private Const cNOTES_BLOCKED_TEXT As String = "The notes box on this slide is grouped with other shapes, or there is more " & _
    "than one notes box, so its rows cannot be told apart. Ungroup it from the other shapes, or keep one notes box,"
Private Const cNOTES_LEFT_RATIO As Single = 0.7!     ' the box takes the right 30%
Private Const cNOTES_MARGIN As Single = 18!          ' from the slide edge
Private Const cNOTES_BELOW_DIVIDER As Single = 9!    ' gap under a PL Tools title divider
Private Const cNOTES_PAD As Single = 6!              ' inside the frame
Private Const cNOTES_GAP As Single = 6!              ' badge to text box
Private Const cNOTES_OVERLAP_PENALTY As Single = 10000! ' PairGap: badge reaching into its text box
Private Const cNOTES_ROW_GAP As Single = 4!
Private Const cNOTES_MIN_TEXT_WIDTH As Single = 36!
Private Const cNOTES_FONT_SIZE As Single = 11!
Private Const cNOTES_LINE_WEIGHT As Single = 0.5!

' Highlight box (Manual > Add Highlight Box): outline in the badge color.
Private Const cHIGHLIGHT_TAG As String = "PL_HIGHLIGHT"
Private Const cHIGHLIGHT_NAME As String = "PL_HighlightBox"
Private Const cHIGHLIGHT_WEIGHT As Single = 1.5!
Private Const cHIGHLIGHT_WIDTH_RATIO As Single = 0.25!
Private Const cHIGHLIGHT_HEIGHT_RATIO As Single = 0.15!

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
' Badge (Manual > Add Badge, Badge Settings)
' =====================================================================
' Adds the next badge (circle or rounded square) to the slide being viewed and
' selects it. A badge holds a position written in the chosen style:
' 1, 2, 3 / A, B, C (Z, AA, AB) / a, b, c.
' Position: a selected PL Tools badge whose text reads as a position in any
'   style ("10", "C", "c") -> that position + 1, written in the chosen style;
'   otherwise 1 right after the style was changed; otherwise the last position
'   made in this presentation this session + 1; with none yet, the highest
'   badge position in the presentation + 1 (1 at first).
' Inserting: when that position comes from a selected badge and is already on
'   the slide, the badges from there on move up by one with their notes box rows
'   (MakeRoomForBadge). Later slides are not changed (Renumber Badges there).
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
    number = NextBadgeNumber(sld, selectedBadge)

    ' Inserting: only when the selected badge is written in the style new badges
    ' get (an A selected while numbers are set does not move the numbers).
    Dim inserting As Boolean
    If Not selectedBadge Is Nothing Then
        If BadgeNumber(selectedBadge) >= 0 Then
            If LabelStyle(ShapeLabel(selectedBadge)) = LabelStyle(BadgeLabel(number)) Then
                inserting = SlideHasBadge(sld, BadgeLabel(number))
            End If
        End If
    End If
    Dim notesGroup As Shape
    Dim notesFrame As Shape
    If inserting Then
        If FindNotesBox(sld, notesGroup, notesFrame) = 2 Then
            PL_MsgBox "Badge " & BadgeLabel(number) & " is already on this slide, so the badges from there on and their " & _
                      "notes box rows would move up by one. " & cNOTES_BLOCKED_TEXT & " and add the badge again. " & _
                      "Nothing was changed.", vbExclamation, "Badge"
            Exit Sub
        End If
    End If

    Dim sizePt As Single
    sizePt = Settings_GetBadgeSize() * 72!

    Dim leftPos As Single
    Dim topPos As Single
    Call BadgePosition(win, sld, sizePt, selectedBadge, selectedShape, leftPos, topPos)

    Dim changing As Boolean
    changing = True
    PL_BeginUndoEntry
    If inserting Then Call MakeRoomForBadge(sld, number)
    Dim shp As Shape
    Set shp = CreateBadgeShape(sld, number, leftPos, topPos, sizePt)

    ' Selecting can fail outside the slide pane; the badge itself is complete.
    On Error Resume Next
    shp.Select msoTrue
    On Error GoTo ErrHandler
    ' After an insertion the next badge added without one selected goes on from
    ' the highest number on the slide, not from the one put in between.
    If inserting Then
        Call RememberBadgeNumber(pres, HighestInStyle(AllSlideBadges(sld), LabelStyle(BadgeLabel(number))))
    Else
        Call RememberBadgeNumber(pres, number)
    End If
    PL_ReportResult "Badge " & BadgeLabel(number)
    Exit Sub

ErrHandler:
    Dim errText As String
    errText = "Error #" & Err.Number & vbCrLf & Err.Description
    If changing Then errText = errText & vbCrLf & vbCrLf & "Use Undo (Ctrl+Z) to take back what was changed."
    PL_MsgBox errText, vbCritical, cRoutine
End Sub

' A badge on the slide. The badge copies inside a notes box are not: they must
' not count when the next badge number is worked out.
Private Function IsBadgeShape(ByVal shp As Shape) As Boolean
    On Error Resume Next
    If shp.Tags(cNOTES_TAG) <> "" Then Exit Function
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
    BadgeLabel = BadgeLabelIn(number, Settings_GetBadgeStyle())
End Function

' The same in a given style: number, upper or lower.
Private Function BadgeLabelIn(ByVal number As Long, ByVal style As String) As String
    If style = "number" Or number < 1 Then
        BadgeLabelIn = CStr(number)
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
    BadgeLabelIn = s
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
        Set firstShape = PL_SelectedShapes(sel)(1)
        If IsBadgeShape(firstShape) Then Set badge = firstShape
    End If
SafeExit:
End Sub

Private Function NextBadgeNumber(ByVal sld As Slide, ByVal selectedBadge As Shape) As Long
    Dim pres As Presentation
    Set pres = sld.Parent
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
    ' The remembered number is not taken back by Undo; never repeat a number
    ' that is on this slide.
    If SlideHasBadge(sld, BadgeLabel(NextBadgeNumber)) Then
        NextBadgeNumber = HighestInStyle(AllSlideBadges(sld), LabelStyle(BadgeLabel(NextBadgeNumber))) + 1
    End If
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
    Call SetRememberedBadge(pres, number)
    m_bBadgeRestart = False
End Sub

' Without ending the restart a badge style change asked for.
Private Sub SetRememberedBadge(ByVal pres As Presentation, ByVal number As Long)
    If m_oBadgeLast Is Nothing Then Set m_oBadgeLast = CreateObject("Scripting.Dictionary")
    m_oBadgeLast(BadgeKey(pres)) = number
End Sub

' Highest badge position in the presentation, or on one slide when onlySlide is set.
Private Function HighestBadgeNumber(ByVal pres As Presentation, ByVal onlySlide As Slide, _
                                    Optional ByRef highestShape As Shape) As Long
    Dim sld As Slide
    Dim shp As Shape
    Dim best As Long
    Dim onlyId As Long
    ' Compare slides by SlideID: two references to one slide need not be "Is"-equal.
    If Not onlySlide Is Nothing Then onlyId = onlySlide.SlideID
    For Each sld In pres.Slides
        If onlyId = 0 Or sld.SlideID = onlyId Then
            For Each shp In sld.Shapes
                Call HighestBadgeIn(shp, best, highestShape)
            Next shp
        End If
    Next sld
    HighestBadgeNumber = best
End Function

' Badges inside groups count too (a screenshot grouped with its badges), the
' same badges Add Notes Box lists; notes box parts never count.
Private Sub HighestBadgeIn(ByVal shp As Shape, ByRef best As Long, ByRef highestShape As Shape)
    If NotesRole(shp) <> "" Then Exit Sub
    Dim subShp As Shape
    If shp.Type = msoGroup Then
        For Each subShp In shp.GroupItems
            Call HighestBadgeIn(subShp, best, highestShape)
        Next subShp
        Exit Sub
    End If
    If Not IsBadgeShape(shp) Then Exit Sub
    Dim n As Long
    n = BadgeNumber(shp)
    If n > best Then
        best = n
        Set highestShape = shp
    End If
End Sub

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

' Badges are circles; the number is white or black, whichever reads better on the fill.
Private Function CreateBadgeShape(ByVal sld As Slide, ByVal number As Long, ByVal leftPos As Single, _
                                  ByVal topPos As Single, ByVal sizePt As Single) As Shape
    Dim label As String
    label = BadgeLabel(number)

    Dim fillRgb As Long
    fillRgb = Settings_HexToRGB(Settings_GetBadgeFillColor())

    Dim shp As Shape
    Set shp = sld.Shapes.AddShape(msoShapeOval, leftPos, topPos, sizePt, sizePt)
    On Error GoTo Failed
    shp.Name = cBADGE_NAME_PREFIX & "_" & label
    shp.Tags.Add cBADGE_TAG, "1"
    shp.Line.Visible = msoFalse
    shp.Shadow.Visible = msoFalse
    shp.Fill.Visible = msoTrue
    shp.Fill.Solid
    shp.Fill.ForeColor.RGB = fillRgb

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
            .Font.Size = sizePt * BadgeFontScale(Len(label))
            .Font.Color.RGB = BadgeTextColorFor(fillRgb)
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

' Type size as a share of the badge size: smaller for two and three characters
' so the label fits the badge.
Private Function BadgeFontScale(ByVal labelLength As Long) As Single
    Select Case labelLength
        Case 0, 1: BadgeFontScale = 0.62!
        Case 2: BadgeFontScale = 0.5!
        Case Else: BadgeFontScale = 0.4!
    End Select
End Function

' White or black text for a fill color by the YIQ brightness rule (black from
' 128 up): dark red, gray and black get white; yellow and light colors black.
Private Function BadgeTextColorFor(ByVal fillRgb As Long) As Long
    Dim r As Long
    Dim g As Long
    Dim b As Long
    r = fillRgb And &HFF&
    g = (fillRgb \ &H100&) And &HFF&
    b = (fillRgb \ &H10000) And &HFF&
    If (r * 299& + g * 587& + b * 114&) >= 128000 Then
        BadgeTextColorFor = 0
    Else
        BadgeTextColorFor = &HFFFFFF
    End If
End Function

' =====================================================================
' Renumber Badges (Manual > Renumber Badges) and the shift Add Badge makes
' =====================================================================
' Closes the gaps in the badge numbers on the slide being viewed: 1, 2, 4
' become 1, 2, 3. The order is that of the numbers, not of the places on the
' slide. Badges with the same number (one step pointed out twice) keep sharing
' one. Numbers, capital and small letters are three sequences of their own, and
' every badge keeps the style it is written in.
' First number: 1, unless the slide goes on from the nearest earlier slide with
' badges (BadgeSequenceStart).
' Notes box rows follow their badge. A row whose badge is gone from the slide is
' deleted when it has no text; when it has text the user is asked once, and a
' row that is kept goes to the bottom marked cNOTES_KEPT_LABEL, so its old
' number cannot be mistaken for the badge that has that number now.
' Text inside descriptions ("after step 2") is never changed.
Public Sub RenumberBadges()
    Const cRoutine As String = "RenumberBadges"
    Const cTITLE As String = "Renumber Badges"
    On Error GoTo ErrHandler

    If Presentations.Count = 0 Then
        PL_MsgBox "No presentation is currently open.", vbExclamation, cTITLE
        Exit Sub
    End If
    Dim sld As Slide
    On Error Resume Next
    Set sld = ActiveWindow.View.Slide
    On Error GoTo ErrHandler
    If sld Is Nothing Then
        PL_MsgBox "Open a slide in Normal view, then renumber its badges.", vbExclamation, cTITLE
        Exit Sub
    End If

    ' Rows are paired by their ids, so rows of two boxes would get mixed up.
    Dim grp As Shape
    Dim frame As Shape
    If FindNotesBox(sld, grp, frame) = 2 Then
        PL_MsgBox cNOTES_BLOCKED_TEXT & " and renumber again. Nothing was changed.", vbExclamation, cTITLE
        Exit Sub
    End If

    ' Without badges a notes box may still have the rows of deleted ones.
    Dim badges As Collection
    Set badges = AllSlideBadges(sld)
    If badges.Count = 0 And CollectNotesParts(sld).Count = 0 Then
        PL_MsgBox "There are no badges on this slide.", vbExclamation, cTITLE
        Exit Sub
    End If

    ' 1. Work everything out and ask; nothing changes yet.
    Dim labelMap As Object
    Set labelMap = CreateObject("Scripting.Dictionary")
    Dim changes As Long
    Dim continuedNote As String
    Dim styleName As Variant
    For Each styleName In Array("number", "upper", "lower")
        If Not MapBadgeSequence(sld, badges, CStr(styleName), labelMap, changes, continuedNote) Then
            PL_ReportResult "Canceled", False
            Exit Sub
        End If
    Next styleName

    Dim emptyRows As Collection
    Dim textRows As Collection
    Dim rowList As String
    Call FindRowsWithoutBadge(sld, labelMap, emptyRows, textRows, rowList, changes)

    Dim deleteTextRows As Boolean
    If textRows.Count > 0 Then
        Select Case PL_MsgBox("The badges of these notes box rows are no longer on the slide, but the rows have text:" & _
                              vbCrLf & rowList & vbCrLf & vbCrLf & "Delete these rows?" & vbCrLf & _
                              "(No: keep them at the bottom of the box, marked " & cNOTES_KEPT_LABEL & ". Cancel: change nothing.)", _
                              vbYesNoCancel + vbQuestion + vbDefaultButton2, cTITLE)
            Case vbYes
                deleteTextRows = True
            Case vbNo
                deleteTextRows = False
            Case Else
                PL_ReportResult "Canceled", False
                Exit Sub
        End Select
    End If

    If changes = 0 And emptyRows.Count + textRows.Count = 0 Then
        If continuedNote = "" Then
            PL_MsgBox "The badge numbers are already in order.", vbInformation, cTITLE
        Else
            PL_MsgBox "The badge numbers are already in order. " & continuedNote, vbInformation, cTITLE
        End If
        PL_ReportResult "In order"
        Exit Sub
    End If

    ' 2. Change.
    Dim changing As Boolean
    changing = True
    PL_BeginUndoEntry
    Call DeleteNotesRows(emptyRows)
    If deleteTextRows Then
        Call DeleteNotesRows(textRows)
    Else
        Call MarkRowsKept(textRows)
    End If
    Call ApplyBadgeLabels(sld, badges, labelMap)

    Dim reapplied As Long
    Dim notKept As Long
    If emptyRows.Count + textRows.Count > 0 Then
        Dim added As Long
        Dim repaired As Long
        Dim noRoom As Boolean
        Dim built As Shape
        Set built = BuildNotesBox(sld, False, added, repaired, reapplied, notKept, noRoom)
    End If

    ' The next badge added without one selected goes on from this slide.
    Dim highest As Long
    highest = HighestInStyle(badges, Settings_GetBadgeStyle())
    If highest > 0 Then Call SetRememberedBadge(sld.Parent, highest)

    If reapplied + notKept > 0 Then
        Dim animNote As String
        animNote = "The notes box was ungrouped and grouped again to repair its rows. Its animation was set again with " & _
                   "the basic settings (effect, start, duration, delay, direction)."
        If notKept > 0 Then animNote = animNote & " " & notKept & _
                                       " effect(s) could not be kept as they were (click triggers, or ones that could not be set again)."
        PL_MsgBox animNote & " Check it in the Animation Pane, or use Undo (Ctrl+Z).", vbInformation, cTITLE
    End If
    PL_ReportResult "Renumbered"
    Exit Sub

ErrHandler:
    Dim errText As String
    errText = "Error #" & Err.Number & vbCrLf & Err.Description
    If changing Then errText = errText & vbCrLf & vbCrLf & "Use Undo (Ctrl+Z) to take back what was changed."
    PL_MsgBox errText, vbCritical, cRoutine
End Sub

' Every badge on the slide whose text is a position, groups included, copies
' with the same number too (CollectSlideBadges keeps one per label).
Private Function AllSlideBadges(ByVal sld As Slide) As Collection
    Dim found As Collection
    Set found = New Collection
    Dim shp As Shape
    For Each shp In sld.Shapes
        Call AddBadgesIn(shp, found)
    Next shp
    Set AllSlideBadges = found
End Function

Private Sub AddBadgesIn(ByVal shp As Shape, ByVal found As Collection)
    If NotesRole(shp) <> "" Then Exit Sub
    Dim subShp As Shape
    If shp.Type = msoGroup Then
        For Each subShp In shp.GroupItems
            Call AddBadgesIn(subShp, found)
        Next subShp
    ElseIf IsBadgeShape(shp) Then
        If BadgeNumber(shp) >= 0 Then found.Add shp
    End If
End Sub

Private Function ShapeLabel(ByVal shp As Shape) As String
    ShapeLabel = Trim$(shp.TextFrame.TextRange.Text)
End Function

' The badge style a label is written in: number, upper or lower.
Private Function LabelStyle(ByVal label As String) As String
    If Not (label Like "*[!0-9]*") Then
        LabelStyle = "number"
    ElseIf label = UCase$(label) Then
        LabelStyle = "upper"
    Else
        LabelStyle = "lower"
    End If
End Function

' One form for labels that mean the same position ("03" and "3"), so a badge and
' its row are matched whichever way someone typed the number.
Private Function LabelKey(ByVal label As String) As String
    LabelKey = label
    If BadgeTextNumber(label) >= 0 Then LabelKey = BadgeLabelIn(BadgeTextNumber(label), LabelStyle(label))
End Function

Private Function SlideHasBadge(ByVal sld As Slide, ByVal label As String) As Boolean
    Dim shp As Shape
    For Each shp In AllSlideBadges(sld)
        If LabelKey(ShapeLabel(shp)) = LabelKey(label) Then SlideHasBadge = True
    Next shp
End Function

Private Function HighestInStyle(ByVal badges As Collection, ByVal styleName As String) As Long
    Dim shp As Shape
    For Each shp In badges
        If LabelStyle(ShapeLabel(shp)) = styleName Then
            If BadgeNumber(shp) > HighestInStyle Then HighestInStyle = BadgeNumber(shp)
        End If
    Next shp
End Function

' Adds old label (LabelKey) -> new label for every badge label of one style (the unchanged
' ones too: labelMap also says which labels are on the slide). changes counts
' the ones that differ. False when the user canceled.
Private Function MapBadgeSequence(ByVal sld As Slide, ByVal badges As Collection, ByVal styleName As String, _
                                  ByVal labelMap As Object, ByRef changes As Long, ByRef continuedNote As String) As Boolean
    MapBadgeSequence = True
    Dim used As Object
    Set used = CreateObject("Scripting.Dictionary")
    Dim shp As Shape
    Dim smallest As Long
    Dim highest As Long
    Dim n As Long
    smallest = -1
    For Each shp In badges
        If LabelStyle(ShapeLabel(shp)) = styleName Then
            n = BadgeNumber(shp)
            used(n) = True
            If smallest < 0 Or n < smallest Then smallest = n
            If n > highest Then highest = n
        End If
    Next shp
    If smallest < 0 Then Exit Function

    ' The rows still tell where the numbers started when the first badges are gone.
    Dim rowBadge As Object
    Dim rowText As Object
    Dim rowKeys As Object
    Dim rowKey As Variant
    Dim label As String
    Dim smallestSeen As Long
    smallestSeen = smallest
    Call PairedNotesRows(sld, rowBadge, rowText, rowKeys)
    For Each rowKey In rowKeys.Keys
        label = NotesRowLabel(rowKey, rowBadge)
        n = BadgeTextNumber(label)
        If n >= 0 And n < smallestSeen Then
            If LabelStyle(label) = styleName Then smallestSeen = n
        End If
    Next rowKey

    Dim nextNumber As Long
    nextNumber = BadgeSequenceStart(sld, styleName, smallest, smallestSeen, continuedNote)
    If nextNumber < 0 Then
        MapBadgeSequence = False
        Exit Function
    End If

    ' In order of the old numbers.
    Dim position As Variant
    For Each position In SortedNumbers(used)
        For Each shp In badges
            If BadgeNumber(shp) = position And LabelStyle(ShapeLabel(shp)) = styleName Then
                labelMap(LabelKey(ShapeLabel(shp))) = BadgeLabelIn(nextNumber, styleName)
                If ShapeLabel(shp) <> BadgeLabelIn(nextNumber, styleName) Then changes = changes + 1
            End If
        Next shp
        nextNumber = nextNumber + 1
    Next position
End Function

Private Function SortedNumbers(ByVal used As Object) As Variant
    Dim numbers As Variant
    numbers = used.Keys
    Dim i As Long
    Dim j As Long
    Dim cur As Long
    For i = 1 To UBound(numbers)
        cur = numbers(i)
        j = i - 1
        Do While j >= 0
            If numbers(j) <= cur Then Exit Do
            numbers(j + 1) = numbers(j)
            j = j - 1
        Loop
        numbers(j + 1) = cur
    Next i
    SortedNumbers = numbers
End Function

' First number of a slide's sequence; -1 when the user canceled.
' 1 (or 0) when the slide has it, on a badge or a notes box row (smallestSeen),
' or no earlier slide has badges of this style. Otherwise the numbers may go on
' from the nearest earlier slide with badges: they do when they start right after
' that slide's highest number; in any other case (badges added there since, or
' the first ones deleted here) only the user knows.
Private Function BadgeSequenceStart(ByVal sld As Slide, ByVal styleName As String, ByVal smallest As Long, _
                                    ByVal smallestSeen As Long, ByRef continuedNote As String) As Long
    BadgeSequenceStart = 1
    If smallest = 0 Then BadgeSequenceStart = 0
    If smallestSeen <= 1 Then Exit Function

    Dim i As Long
    Dim earlier As Long
    Dim earlierSlide As Long
    For i = sld.SlideIndex - 1 To 1 Step -1
        earlier = HighestInStyle(AllSlideBadges(sld.Parent.Slides(i)), styleName)
        If earlier > 0 Then
            earlierSlide = i
            Exit For
        End If
    Next i
    If earlierSlide = 0 Then Exit Function

    If smallestSeen <> earlier + 1 Then
        Select Case PL_MsgBox("The badges on this slide start at " & BadgeLabelIn(smallest, styleName) & _
                              ", and slide " & earlierSlide & " goes up to " & BadgeLabelIn(earlier, styleName) & "." & _
                              vbCrLf & vbCrLf & "Continue from slide " & earlierSlide & " (start at " & _
                              BadgeLabelIn(earlier + 1, styleName) & ")?" & vbCrLf & _
                              "(No: start at " & BadgeLabelIn(1, styleName) & ". Cancel: change nothing.)", _
                              vbYesNoCancel + vbQuestion, "Renumber Badges")
            Case vbYes
                BadgeSequenceStart = earlier + 1
            Case vbNo
                BadgeSequenceStart = 1
            Case Else
                BadgeSequenceStart = -1
        End Select
        Exit Function
    End If
    BadgeSequenceStart = earlier + 1
    continuedNote = "They continue from slide " & earlierSlide & ", which goes up to " & BadgeLabelIn(earlier, styleName) & ". " & _
                    "To start at " & BadgeLabelIn(1, styleName) & " here, type " & BadgeLabelIn(1, styleName) & _
                    " in the first badge and renumber again."
End Function

' Notes box rows whose badge is not on the slide: emptyRows and textRows hold
' the row's shapes as a Collection each, rowList names the ones with text. Rows
' whose badge text is not a position (typed by someone) are left alone, and so
' is a row kept before (cNOTES_KEPT_LABEL) as long as it has text. changes also
' counts rows that have their badge but write its number another way ("03").
Private Sub FindRowsWithoutBadge(ByVal sld As Slide, ByVal labelMap As Object, ByRef emptyRows As Collection, _
                                 ByRef textRows As Collection, ByRef rowList As String, ByRef changes As Long)
    Set emptyRows = New Collection
    Set textRows = New Collection
    Dim rowBadge As Object
    Dim rowText As Object
    Dim rowKeys As Object
    Call PairedNotesRows(sld, rowBadge, rowText, rowKeys)

    Dim rowKey As Variant
    Dim label As String
    Dim description As String
    Dim rowParts As Collection
    For Each rowKey In rowKeys.Keys
        label = NotesRowLabel(rowKey, rowBadge)
        If labelMap.Exists(LabelKey(label)) Then
            If labelMap(LabelKey(label)) <> label Then changes = changes + 1
        End If
        If Not labelMap.Exists(LabelKey(label)) And (BadgeTextNumber(label) >= 0 Or label = cNOTES_KEPT_LABEL) Then
            description = ""
            Set rowParts = New Collection
            If rowBadge.Exists(rowKey) Then rowParts.Add rowBadge(rowKey)
            If rowText.Exists(rowKey) Then
                rowParts.Add rowText(rowKey)
                description = rowText(rowKey).TextFrame.TextRange.Text
                description = Trim$(Replace(Replace(Replace(description, vbCr, " "), vbVerticalTab, " "), vbTab, " "))
            End If
            If description = "" Then
                emptyRows.Add rowParts
            ElseIf label <> cNOTES_KEPT_LABEL Then
                textRows.Add rowParts
                If Len(description) > 40 Then description = Left$(description, 40) & "..."
                rowList = rowList & vbCrLf & "  " & label & ": " & description
            End If
        End If
    Next rowKey
End Sub

' The notes box rows of a slide as Add Notes Box pairs them (PairNotesParts);
' rowKeys holds the key of every row, whichever part it still has.
Private Sub PairedNotesRows(ByVal sld As Slide, ByRef rowBadge As Object, ByRef rowText As Object, ByRef rowKeys As Object)
    Set rowBadge = CreateObject("Scripting.Dictionary")
    Set rowText = CreateObject("Scripting.Dictionary")
    Set rowKeys = CreateObject("Scripting.Dictionary")
    Dim usedIds As Object
    Set usedIds = CreateObject("Scripting.Dictionary")
    Dim newIds() As String
    Call PairNotesParts(CollectNotesParts(sld), rowBadge, rowText, usedIds, newIds)
    Dim rowKey As Variant
    For Each rowKey In rowBadge.Keys
        rowKeys(rowKey) = True
    Next rowKey
    For Each rowKey In rowText.Keys
        rowKeys(rowKey) = True
    Next rowKey
End Sub

Private Function NotesRowLabel(ByVal rowKey As Variant, ByVal rowBadge As Object) As String
    If rowBadge.Exists(rowKey) Then
        NotesRowLabel = ShapeLabel(rowBadge(rowKey))
    Else
        NotesRowLabel = NotesRowIdLabel(CStr(rowKey))
    End If
End Function

' The only place that deletes notes box parts: rows without a badge, empty or
' confirmed by the user (RenumberBadges).
Private Sub DeleteNotesRows(ByVal rows As Collection)
    Dim rowParts As Collection
    Dim shp As Shape
    For Each rowParts In rows
        For Each shp In rowParts
            shp.Delete
        Next shp
    Next rowParts
End Sub

Private Sub MarkRowsKept(ByVal rows As Collection)
    Dim rowParts As Collection
    Dim shp As Shape
    For Each rowParts In rows
        For Each shp In rowParts
            ' ApplyBadgeLabels gives rows with one label ids of their own.
            shp.Tags.Add cNOTES_ROW_TAG, cNOTES_KEPT_LABEL & "_" & shp.Id
            If NotesRole(shp) = "badge" Then Call SetBadgeLabel(shp, cNOTES_KEPT_LABEL)
        Next shp
        ' Both parts of a row share one id.
        If rowParts.Count = 2 Then rowParts(2).Tags.Add cNOTES_ROW_TAG, rowParts(1).Tags(cNOTES_ROW_TAG)
    Next rowParts
End Sub

' Writes the new labels (labelMap: old -> new) on the slide's badges and on the
' notes box rows, all worked out from the old labels first, so 3 -> 2 and
' 4 -> 3 cannot run into each other. Row ids follow the new labels.
Private Sub ApplyBadgeLabels(ByVal sld As Slide, ByVal badges As Collection, ByVal labelMap As Object)
    Dim rowBadge As Object
    Dim rowText As Object
    Dim rowKeys As Object
    Call PairedNotesRows(sld, rowBadge, rowText, rowKeys)

    Dim shp As Shape
    For Each shp In badges
        If labelMap.Exists(LabelKey(ShapeLabel(shp))) Then Call SetBadgeLabel(shp, labelMap(LabelKey(ShapeLabel(shp))))
    Next shp

    Dim usedIds As Object
    Set usedIds = CreateObject("Scripting.Dictionary")
    Dim rowKey As Variant
    Dim label As String
    Dim rowId As String
    For Each rowKey In rowKeys.Keys
        label = NotesRowLabel(rowKey, rowBadge)
        If labelMap.Exists(LabelKey(label)) Then label = labelMap(LabelKey(label))
        If label = "" Then
            rowId = FreeRowId(NotesRowIdLabel(CStr(rowKey)), usedIds)
        Else
            rowId = FreeRowId(NotesRowIdLabel(label), usedIds)
        End If
        If rowBadge.Exists(rowKey) Then
            Call SetBadgeLabel(rowBadge(rowKey), label)
            Call SetNotesRowId(rowBadge(rowKey), rowId)
        End If
        If rowText.Exists(rowKey) Then
            Call SetNotesRowId(rowText(rowKey), rowId)
            If Left$(rowText(rowKey).Name, 13) = "PL_NotesText_" Then rowText(rowKey).Name = "PL_NotesText_" & label
        End If
    Next rowKey
End Sub

Private Sub SetNotesRowId(ByVal shp As Shape, ByVal rowId As String)
    If shp.Tags(cNOTES_ROW_TAG) <> rowId Then shp.Tags.Add cNOTES_ROW_TAG, rowId
End Sub

' New text on a badge or a badge copy. The type size follows the number of
' characters (9 -> 10) unless someone chose a size of their own.
Private Sub SetBadgeLabel(ByVal shp As Shape, ByVal newLabel As String)
    Dim oldLabel As String
    oldLabel = ShapeLabel(shp)
    If StrComp(oldLabel, newLabel, vbBinaryCompare) = 0 Then Exit Sub
    Dim ownSize As Boolean
    With shp.TextFrame.TextRange
        ownSize = (Abs(.Font.Size - shp.Height * BadgeFontScale(Len(oldLabel))) > 0.1)
        .Text = newLabel
        If Not ownSize Then .Font.Size = shp.Height * BadgeFontScale(Len(newLabel))
    End With
    If oldLabel <> "" And Right$(shp.Name, Len(oldLabel) + 1) = "_" & oldLabel Then
        shp.Name = Left$(shp.Name, Len(shp.Name) - Len(oldLabel)) & newLabel
    End If
End Sub

' Add Badge with a badge selected, when number is already on the slide: that
' badge and the ones right after it (up to the first gap) move up by one, with
' their notes box rows. When only a row has the number (its badge was deleted),
' nothing moves: the new badge takes that row's place on the slide again.
Private Sub MakeRoomForBadge(ByVal sld As Slide, ByVal number As Long)
    Dim badges As Collection
    Set badges = AllSlideBadges(sld)
    Dim taken As Object
    Set taken = CreateObject("Scripting.Dictionary")
    Dim shp As Shape
    For Each shp In badges
        taken(LabelKey(ShapeLabel(shp))) = True
    Next shp

    ' A row whose badge is gone holds its number too: it moves along instead of
    ' ending up beside another row with the same number.
    Dim rowBadge As Object
    Dim rowText As Object
    Dim rowKeys As Object
    Dim rowKey As Variant
    Call PairedNotesRows(sld, rowBadge, rowText, rowKeys)
    For Each rowKey In rowKeys.Keys
        taken(LabelKey(NotesRowLabel(rowKey, rowBadge))) = True
    Next rowKey

    Dim labelMap As Object
    Set labelMap = CreateObject("Scripting.Dictionary")
    Dim n As Long
    n = number
    Do While taken.Exists(BadgeLabel(n))
        labelMap(BadgeLabel(n)) = BadgeLabel(n + 1)
        n = n + 1
    Loop
    Call ApplyBadgeLabels(sld, badges, labelMap)
End Sub

' =====================================================================
' Notes box (Manual > Add Notes Box)
' =====================================================================
' Puts a box in the right 30% of each target slide with one row per badge on
' the slide: a copy of the badge and a text box for its description.
' A slide that already has a notes box keeps its box where the user put it:
' badges it does not list yet are added after asking once for all slides, and
' its rows are lined up again (so a long description no longer overlaps the
' next row). Rows whose badge is gone from the slide are kept and reported;
' their text was written by someone. Targets: the slides selected in the
' thumbnail pane or slide sorter, otherwise the slide being viewed.
Public Sub AddNotesBox()
    Const cRoutine As String = "AddNotesBox"
    On Error GoTo ErrHandler

    If Presentations.Count = 0 Then
        PL_MsgBox "No presentation is currently open.", vbExclamation, "Notes Box"
        Exit Sub
    End If

    Dim targets As Collection
    Set targets = ManualTargetSlides(ActiveWindow)
    If targets.Count = 0 Then
        PL_MsgBox "Open a slide in Normal view, or select slides in the thumbnail pane, then add the notes box.", vbExclamation, "Notes Box"
        Exit Sub
    End If

    ' Pass 1: what each slide needs; nothing changes yet.
    Dim sld As Slide
    Dim labels() As String
    Dim badges() As Shape
    Dim n As Long
    Dim order() As Long
    Dim i As Long
    Dim grp As Shape
    Dim frame As Shape
    Dim rowLabels As Object
    Dim rowKey As Variant
    Dim missing As String
    Dim orphans As String
    Dim missingText As String
    Dim orphanText As String
    Dim noBadgeSlides As String
    Dim blockedSlides As String
    Dim newBoxes As Long
    Dim oldBoxes As Long
    Dim newBoxSlides As String

    For Each sld In targets
        Call CollectSlideBadges(sld, labels, badges, n)
        Select Case FindNotesBox(sld, grp, frame)
            Case 0
                If n = 0 Then
                    noBadgeSlides = JoinListItem(noBadgeSlides, CStr(sld.SlideIndex))
                Else
                    newBoxes = newBoxes + 1
                    newBoxSlides = JoinListItem(newBoxSlides, CStr(sld.SlideIndex))
                End If
            Case 1
                oldBoxes = oldBoxes + 1
                Set rowLabels = NotesRowLabels(sld)
                missing = ""
                If n > 0 Then
                    order = OrderByLabel(labels, n)
                    For i = 0 To n - 1
                        If Not rowLabels.Exists(labels(order(i))) Then missing = JoinListItem(missing, labels(order(i)))
                    Next i
                End If
                If missing <> "" Then missingText = missingText & vbCrLf & "  Slide " & sld.SlideIndex & ": " & missing
                orphans = ""
                For Each rowKey In rowLabels.Keys
                    If Not LabelInList(CStr(rowKey), labels, n) Then orphans = JoinListItem(orphans, CStr(rowKey))
                Next rowKey
                If orphans <> "" Then orphanText = orphanText & vbCrLf & "  Slide " & sld.SlideIndex & ": " & orphans
            Case Else
                blockedSlides = JoinListItem(blockedSlides, CStr(sld.SlideIndex))
        End Select
    Next sld

    If newBoxes = 0 And oldBoxes = 0 Then
        Dim nothingMsg As String
        If noBadgeSlides <> "" Then nothingMsg = "No badges on slide " & noBadgeSlides & ". Add badges first, then add the notes box."
        If blockedSlides <> "" Then nothingMsg = JoinLines(nothingMsg, BlockedNotesMessage(blockedSlides))
        PL_MsgBox nothingMsg, vbExclamation, "Notes Box"
        PL_ReportResult "Notes: none", False
        Exit Sub
    End If

    Dim addMissing As Boolean
    If missingText <> "" Then
        Dim question As String
        question = "The notes box does not list these badges yet:" & missingText & vbCrLf & vbCrLf & _
                   "Add them?" & vbCrLf & "(No: only line the rows up again.)"
        If newBoxSlides <> "" Then
            question = question & vbCrLf & vbCrLf & "Slide " & newBoxSlides & _
                       " has no notes box yet; it gets one either way (Cancel: change nothing)."
        End If
        Select Case PL_MsgBox(question, vbYesNoCancel + vbQuestion, "Notes Box")
            Case vbYes
                addMissing = True
            Case vbNo
                addMissing = False
            Case Else
                PL_ReportResult "Notes canceled", False
                Exit Sub
        End Select
    End If

    ' Pass 2: build or update.
    PL_BeginUndoEntry
    Dim added As Long
    Dim repaired As Long
    Dim lastBox As Shape
    Dim built As Shape
    Dim doneSlides As String
    Dim workingSlide As Long
    Dim reapplied As Long
    Dim notKept As Long
    Dim animBefore As Long
    Dim animSlides As String
    Dim noRoom As Boolean
    Dim noRoomSlides As String
    For Each sld In targets
        workingSlide = sld.SlideIndex
        animBefore = reapplied + notKept
        noRoom = False
        Set built = BuildNotesBox(sld, addMissing, added, repaired, reapplied, notKept, noRoom)
        If Not built Is Nothing Then
            Set lastBox = built
            doneSlides = JoinListItem(doneSlides, CStr(workingSlide))
        End If
        If reapplied + notKept > animBefore Then animSlides = JoinListItem(animSlides, CStr(workingSlide))
        If noRoom Then noRoomSlides = JoinListItem(noRoomSlides, CStr(workingSlide))
    Next sld
    workingSlide = 0

    If targets.Count = 1 And Not lastBox Is Nothing Then
        On Error Resume Next
        If lastBox.Type = msoGroup Then
            lastBox.Select msoTrue
        Else
            ' A loose box: all its parts, so one drag moves the whole box.
            NotesPartsRange(lastBox.Parent).Select msoTrue
        End If
        On Error GoTo ErrHandler
    End If

    Dim note As String
    If oldBoxes > 0 And missingText = "" Then note = "All badges are already in the notes box; its rows were lined up again."
    If repaired > 0 Then note = JoinLines(note, repaired & " row(s) were missing a part or shared a row with another; " & _
                                         "the missing parts were added and every description was kept.")
    If animSlides <> "" Then
        Dim animNote As String
        animNote = "Slide " & animSlides & ": the notes box was ungrouped and grouped again " & _
                   "(to add or repair rows, or to bring its parts into one group). " & _
                   "Its animation was set again with the basic settings (effect, start, duration, delay, direction)."
        If notKept > 0 Then animNote = animNote & " " & notKept & _
                                       " effect(s) could not be kept as they were (click triggers, or ones that could not be set again)."
        note = JoinLines(note, animNote & " Check it in the Animation Pane, or use Undo (Ctrl+Z).")
    End If
    If noRoomSlides <> "" Then note = JoinLines(note, "Slide " & noRoomSlides & ": a badge copy in the notes box is too wide " & _
                                                "to leave room for the descriptions on the slide; they were kept but run off the slide. " & _
                                                "Make that badge copy smaller and run Add Notes Box again.")
    If orphanText <> "" Then note = JoinLines(note, "These rows were kept, but their badge is no longer on the slide:" & orphanText)
    If noBadgeSlides <> "" Then note = JoinLines(note, "No badges on slide " & noBadgeSlides & "; no notes box was added there.")
    If blockedSlides <> "" Then note = JoinLines(note, BlockedNotesMessage(blockedSlides))
    If note <> "" Then PL_MsgBox note, vbInformation, "Notes Box"
    PL_ReportResult "Notes: " & newBoxes & " new, +" & added & " rows"
    Exit Sub

ErrHandler:
    Dim errText As String
    errText = "Error #" & Err.Number & vbCrLf & Err.Description
    If workingSlide > 0 Then
        errText = errText & vbCrLf & vbCrLf & "Stopped on slide " & workingSlide & "."
        If doneSlides <> "" Then errText = errText & " Slide " & doneSlides & " was already updated."
        errText = errText & vbCrLf & "Use Undo (Ctrl+Z) to take back what was changed."
    End If
    PL_MsgBox errText, vbCritical, cRoutine
End Sub

Private Function BlockedNotesMessage(ByVal slideList As String) As String
    BlockedNotesMessage = "Skipped slide " & slideList & ": its notes box is grouped with other shapes, or there is more than one. " & _
                          "Ungroup it from the other shapes, or keep one notes box, and run Add Notes Box again."
End Function

Private Function JoinListItem(ByVal soFar As String, ByVal addition As String) As String
    If soFar = "" Then
        JoinListItem = addition
    Else
        JoinListItem = soFar & ", " & addition
    End If
End Function

Private Function JoinLines(ByVal soFar As String, ByVal addition As String) As String
    If soFar = "" Then
        JoinLines = addition
    Else
        JoinLines = soFar & vbCrLf & vbCrLf & addition
    End If
End Function

Private Function LabelInList(ByVal label As String, ByRef labels() As String, ByVal n As Long) As Boolean
    LabelInList = (LabelIndex(label, labels, n) >= 0)
End Function

' Index of label in labels(0 .. n-1), or -1.
Private Function LabelIndex(ByVal label As String, ByRef labels() As String, ByVal n As Long) As Long
    Dim i As Long
    LabelIndex = -1
    For i = 0 To n - 1
        If StrComp(labels(i), label, vbBinaryCompare) = 0 Then
            LabelIndex = i
            Exit Function
        End If
    Next i
End Function

' The badge label a row id was made for: "3" -> "3", "3_2" -> "3" (badge
' labels never contain "_").
Private Function NotesRowIdLabel(ByVal rowId As String) As String
    Dim p As Long
    p = InStr(rowId, "_")
    If p > 0 Then
        NotesRowIdLabel = Left$(rowId, p - 1)
    Else
        NotesRowIdLabel = rowId
    End If
End Function

' The slides a Manual command works on: the slides selected in the thumbnail
' pane or slide sorter, otherwise the slide being viewed.
Private Function ManualTargetSlides(ByVal win As DocumentWindow) As Collection
    Dim result As Collection
    Set result = New Collection
    Dim sld As Slide
    Dim explicitSlides As Boolean
    On Error Resume Next
    explicitSlides = (win.Selection.Type = ppSelectionSlides Or win.ViewType = ppViewSlideSorter)
    If explicitSlides Then
        For Each sld In win.Selection.SlideRange
            result.Add sld
        Next sld
    End If
    If result.Count = 0 Then
        Set sld = Nothing
        Set sld = win.View.Slide
        If Not sld Is Nothing Then result.Add sld
    End If
    On Error GoTo 0
    Set ManualTargetSlides = result
End Function

' The PL_NOTES role of a shape: group, frame, badge, text, or "".
Private Function NotesRole(ByVal shp As Shape) As String
    On Error Resume Next
    NotesRole = shp.Tags(cNOTES_TAG)
End Function

' Badges on the slide, inside groups too, one per label; notes boxes are left
' out. labels(i) is the badge text and badges(i) the shape.
Private Sub CollectSlideBadges(ByVal sld As Slide, ByRef labels() As String, ByRef badges() As Shape, ByRef n As Long)
    n = 0
    ReDim labels(0 To 15)
    ReDim badges(0 To 15)
    Dim shp As Shape
    For Each shp In sld.Shapes
        Call CollectBadgesIn(shp, labels, badges, n)
    Next shp
End Sub

Private Sub CollectBadgesIn(ByVal shp As Shape, ByRef labels() As String, ByRef badges() As Shape, ByRef n As Long)
    If NotesRole(shp) <> "" Then Exit Sub
    Dim subShp As Shape
    If shp.Type = msoGroup Then
        For Each subShp In shp.GroupItems
            Call CollectBadgesIn(subShp, labels, badges, n)
        Next subShp
        Exit Sub
    End If
    If Not IsBadgeShape(shp) Then Exit Sub
    If BadgeNumber(shp) < 0 Then Exit Sub
    Dim label As String
    label = Trim$(shp.TextFrame.TextRange.Text)
    If LabelInList(label, labels, n) Then Exit Sub
    If n > UBound(labels) Then
        ReDim Preserve labels(0 To 2 * n)
        ReDim Preserve badges(0 To 2 * n)
    End If
    labels(n) = label
    Set badges(n) = shp
    n = n + 1
End Sub

' Indexes 0 .. n-1 (n >= 1) ordered by badge position, then by text.
Private Function OrderByLabel(ByRef labels() As String, ByVal n As Long) As Long()
    Dim order() As Long
    ReDim order(0 To n - 1)
    Dim i As Long
    Dim j As Long
    Dim cur As Long
    For i = 0 To n - 1
        order(i) = i
    Next i
    For i = 1 To n - 1
        cur = order(i)
        j = i - 1
        Do While j >= 0
            If Not LabelSortsAfter(labels(order(j)), labels(cur)) Then Exit Do
            order(j + 1) = order(j)
            j = j - 1
        Loop
        order(j + 1) = cur
    Next i
    OrderByLabel = order
End Function

Private Function LabelSortsAfter(ByVal a As String, ByVal b As String) As Boolean
    Dim na As Long
    Dim nb As Long
    na = BadgeTextNumber(a)
    nb = BadgeTextNumber(b)
    ' Rows kept without a badge (Renumber Badges) stay at the bottom.
    If (a = cNOTES_KEPT_LABEL) <> (b = cNOTES_KEPT_LABEL) Then
        LabelSortsAfter = (a = cNOTES_KEPT_LABEL)
    ElseIf na <> nb Then
        LabelSortsAfter = (na > nb)
    Else
        LabelSortsAfter = (StrComp(a, b, vbBinaryCompare) > 0)
    End If
End Function

' 0: no notes box parts on the slide. 1: one box: loose notes parts and/or
' groups of notes parts only (grp is such a group); a box whose frame was
' deleted still counts (BuildNotesBox draws a new frame). 2: cannot be used:
' more than one frame, or notes parts grouped together with other shapes.
Private Function FindNotesBox(ByVal sld As Slide, ByRef grp As Shape, ByRef frame As Shape) As Long
    Set grp = Nothing
    Set frame = Nothing
    Dim frames As Long
    Dim parts As Long
    Dim shp As Shape
    Dim subShp As Shape
    Dim partsInside As Long
    Dim othersInside As Long
    For Each shp In sld.Shapes
        If shp.Type = msoGroup Then
            partsInside = 0
            othersInside = 0
            For Each subShp In shp.GroupItems
                Select Case NotesRole(subShp)
                    Case "frame"
                        frames = frames + 1
                        partsInside = partsInside + 1
                        Set frame = subShp
                    Case "badge", "text"
                        partsInside = partsInside + 1
                    Case Else
                        othersInside = othersInside + 1
                End Select
            Next subShp
            If partsInside > 0 Then
                If othersInside > 0 Then
                    FindNotesBox = 2
                    Exit Function
                End If
                parts = parts + partsInside
                Set grp = shp
            End If
        Else
            Select Case NotesRole(shp)
                Case "frame"
                    frames = frames + 1
                    parts = parts + 1
                    Set frame = shp
                Case "badge", "text"
                    parts = parts + 1
            End Select
        End If
    Next shp
    If frames > 1 Then
        FindNotesBox = 2
    ElseIf parts > 0 Then
        FindNotesBox = 1
    End If
End Function

' Ungroups every group made only of notes parts, so all parts are top level,
' and returns their animation (RecordNotesEffects, taken before any group is
' undone) to put back on the new group. altText gets every group's alt text,
' one per line.
Private Function UngroupNotesGroups(ByVal sld As Slide, ByRef notKept As Long, ByRef altText As String) As Collection
    Dim effects As Collection
    Set effects = New Collection
    Dim found As Collection
    Set found = New Collection
    Dim shp As Shape
    Dim subShp As Shape
    Dim onlyParts As Boolean
    For Each shp In sld.Shapes
        If shp.Type = msoGroup Then
            onlyParts = True
            For Each subShp In shp.GroupItems
                If NotesRole(subShp) = "" Or NotesRole(subShp) = "group" Then onlyParts = False
            Next subShp
            If onlyParts Then
                found.Add shp
                If shp.AlternativeText <> "" Then
                    If altText = "" Then
                        altText = shp.AlternativeText
                    Else
                        altText = altText & vbCrLf & shp.AlternativeText
                    End If
                End If
            End If
        End If
    Next shp
    Call RecordNotesEffects(sld, found, effects, notKept)
    For Each shp In found
        shp.Ungroup
    Next shp
    Set UngroupNotesGroups = effects
End Function

' True when the box is one group of notes parts that holds its frame, no notes
' part is loose on the slide or in another group, and every row is whole with
' its own row id, or cannot be made whole (no badge to copy), and with
' addMissing every badge has a row. Then the rows
' are lined up inside the group, so the group and everything on it (animation,
' click triggers, alt text) stay as they are.
Private Function NotesBoxIsWhole(ByVal sld As Slide, ByVal grp As Shape, ByVal frame As Shape, _
                                 ByVal addMissing As Boolean, ByRef labels() As String, ByVal n As Long) As Boolean
    If grp Is Nothing Or frame Is Nothing Then Exit Function
    Dim shp As Shape
    Dim subShp As Shape
    For Each shp In sld.Shapes
        If shp.Type = msoGroup Then
            If shp.Id <> grp.Id Then
                For Each subShp In shp.GroupItems
                    If NotesRole(subShp) <> "" Then Exit Function
                Next subShp
            End If
        ElseIf NotesRole(shp) <> "" Then
            Exit Function
        End If
    Next shp

    Dim rowBadge As Object
    Dim rowText As Object
    Dim usedIds As Object
    Dim present As Object
    Set rowBadge = CreateObject("Scripting.Dictionary")
    Set rowText = CreateObject("Scripting.Dictionary")
    Set usedIds = CreateObject("Scripting.Dictionary")
    Set present = CreateObject("Scripting.Dictionary")
    Dim newIds() As String
    Call PairNotesParts(CollectNotesParts(sld), rowBadge, rowText, usedIds, newIds)
    Dim idx As Long
    For idx = LBound(newIds) To UBound(newIds)
        If newIds(idx) <> "" Then Exit Function
    Next idx
    Dim rowKey As Variant
    For Each rowKey In rowBadge.Keys
        If Not rowText.Exists(rowKey) Then Exit Function
        present(Trim$(rowBadge(rowKey).TextFrame.TextRange.Text)) = True
    Next rowKey
    ' A text box without its badge copy needs a copy only when there is one to
    ' make it from (BuildNotesBox: any badge on the slide, or another row's copy).
    For Each rowKey In rowText.Keys
        If Not rowBadge.Exists(rowKey) Then
            If rowBadge.Count > 0 Or n > 0 Then Exit Function
        End If
    Next rowKey
    If addMissing Then
        For idx = 0 To n - 1
            If Not present.Exists(labels(idx)) Then Exit Function
        Next idx
    End If
    NotesBoxIsWhole = True
End Function

' A row id not used yet on the slide: "3", then "3_2", "3_3", ...
Private Function FreeRowId(ByVal label As String, ByVal usedIds As Object) As String
    Dim rowId As String
    Dim k As Long
    rowId = label
    k = 1
    Do While usedIds.Exists(rowId)
        k = k + 1
        rowId = label & "_" & k
    Loop
    usedIds(rowId) = True
    FreeRowId = rowId
End Function

' Labels of the rows in the slide's notes box, from the same pairing the build
' uses (PairNotesParts): the text of each row badge, and for a text box whose
' badge copy is gone, the label its row was made for (BuildNotesBox puts the
' badge copy back when there is a badge to copy).
Private Function NotesRowLabels(ByVal sld As Slide) As Object
    Dim result As Object
    Dim rowBadge As Object
    Dim rowText As Object
    Dim usedIds As Object
    Set result = CreateObject("Scripting.Dictionary")
    Set rowBadge = CreateObject("Scripting.Dictionary")
    Set rowText = CreateObject("Scripting.Dictionary")
    Set usedIds = CreateObject("Scripting.Dictionary")
    Dim newIds() As String
    Call PairNotesParts(CollectNotesParts(sld), rowBadge, rowText, usedIds, newIds)
    Dim rowKey As Variant
    For Each rowKey In rowBadge.Keys
        result(Trim$(rowBadge(rowKey).TextFrame.TextRange.Text)) = True
    Next rowKey
    For Each rowKey In rowText.Keys
        If Not rowBadge.Exists(rowKey) Then result(NotesRowIdLabel(CStr(rowKey))) = True
    Next rowKey
    Set NotesRowLabels = result
End Function

' Every notes badge and text box on the slide, top level or inside a group.
Private Function CollectNotesParts(ByVal sld As Slide) As Collection
    Dim result As Collection
    Set result = New Collection
    Dim shp As Shape
    Dim subShp As Shape
    For Each shp In sld.Shapes
        If shp.Type = msoGroup Then
            For Each subShp In shp.GroupItems
                Select Case NotesRole(subShp)
                    Case "badge", "text"
                        result.Add subShp
                End Select
            Next subShp
        Else
            Select Case NotesRole(shp)
                Case "badge", "text"
                    result.Add shp
            End Select
        End If
    Next shp
    Set CollectNotesParts = result
End Function

' Pairs notes parts into rows by row id. When several parts hold one row id (a
' part copied in from another box), the badge and text box that sit next to
' each other keep it, so a description stays with the badge beside it whatever
' its number reads; with no text box, the badge whose text matches the id keeps
' it, else the highest one; with no badge, the highest text box. Parts in the
' same place are interchangeable, so the result does not depend on the order of
' the shapes. Every other part gets a free row id in newIds(index) ("" = keeps
' its own), so it becomes a row of its own.
' rowBadge and rowText map row id -> part; usedIds collects every row id.
Private Sub PairNotesParts(ByVal parts As Collection, ByVal rowBadge As Object, ByVal rowText As Object, _
                           ByVal usedIds As Object, ByRef newIds() As String)
    Dim partCount As Long
    partCount = parts.Count
    ReDim newIds(0 To partCount)
    If partCount = 0 Then Exit Sub
    Dim roles() As String
    Dim ids() As String
    Dim kept() As Boolean
    ReDim roles(1 To partCount)
    ReDim ids(1 To partCount)
    ReDim kept(1 To partCount)
    Dim idx As Long
    Dim j As Long
    Dim k As Long
    Dim bestB As Long
    Dim bestT As Long
    For idx = 1 To partCount
        roles(idx) = NotesRole(parts(idx))
        ids(idx) = parts(idx).Tags(cNOTES_ROW_TAG)
        usedIds(ids(idx)) = True
    Next idx

    ' idx is the first part with its row id, so every other one is after it.
    For idx = 1 To partCount
        If ids(idx) <> "" And Not rowBadge.Exists(ids(idx)) And Not rowText.Exists(ids(idx)) Then
            bestB = 0
            bestT = 0
            For j = idx To partCount
                If roles(j) = "badge" And ids(j) = ids(idx) Then
                    For k = idx To partCount
                        If roles(k) = "text" And ids(k) = ids(idx) Then
                            If bestB = 0 Then
                                bestB = j
                                bestT = k
                            ElseIf PairBeats(parts(j), parts(k), parts(bestB), parts(bestT), ids(idx)) Then
                                bestB = j
                                bestT = k
                            End If
                        End If
                    Next k
                End If
            Next j
            If bestB = 0 Then
                ' No badge and text box pair: only badges, or only text boxes.
                For j = idx To partCount
                    If ids(j) = ids(idx) Then
                        If roles(j) = "badge" Then
                            If bestB = 0 Then
                                bestB = j
                            ElseIf BadgeBeats(parts(j), parts(bestB), ids(idx)) Then
                                bestB = j
                            End If
                        ElseIf roles(j) = "text" Then
                            If bestT = 0 Then
                                bestT = j
                            ElseIf parts(j).Top < parts(bestT).Top Then
                                bestT = j
                            End If
                        End If
                    End If
                Next j
            End If
            If bestB > 0 Then
                kept(bestB) = True
                rowBadge.Add ids(idx), parts(bestB)
            End If
            If bestT > 0 Then
                kept(bestT) = True
                rowText.Add ids(idx), parts(bestT)
            End If
        End If
    Next idx

    For idx = 1 To partCount
        If Not kept(idx) Then
            If roles(idx) = "badge" Then
                newIds(idx) = FreeRowId(NotesRowIdLabel(Trim$(parts(idx).TextFrame.TextRange.Text)), usedIds)
                rowBadge.Add newIds(idx), parts(idx)
            Else
                newIds(idx) = FreeRowId(NotesRowIdLabel(ids(idx)), usedIds)
                rowText.Add newIds(idx), parts(idx)
            End If
        End If
    Next idx
End Sub

' Badge b1 with text box t1 is a better row than b2 with t2: they sit closer
' together; at the same distance, the badge text matches the row id; then the
' higher badge, then the higher text box.
Private Function PairBeats(ByVal b1 As Shape, ByVal t1 As Shape, ByVal b2 As Shape, ByVal t2 As Shape, _
                           ByVal rowId As String) As Boolean
    Dim g1 As Single
    Dim g2 As Single
    g1 = PairGap(b1, t1)
    g2 = PairGap(b2, t2)
    If Abs(g1 - g2) > 0.5 Then
        PairBeats = (g1 < g2)
    ElseIf BadgeMatchesRow(b1, rowId) <> BadgeMatchesRow(b2, rowId) Then
        PairBeats = BadgeMatchesRow(b1, rowId)
    ElseIf Abs(b1.Top - b2.Top) > 0.5 Then
        PairBeats = (b1.Top < b2.Top)
    Else
        PairBeats = (t1.Top < t2.Top - 0.5)
    End If
End Function

Private Function BadgeBeats(ByVal b1 As Shape, ByVal b2 As Shape, ByVal rowId As String) As Boolean
    If BadgeMatchesRow(b1, rowId) <> BadgeMatchesRow(b2, rowId) Then
        BadgeBeats = BadgeMatchesRow(b1, rowId)
    Else
        BadgeBeats = (b1.Top < b2.Top - 0.5)
    End If
End Function

' How far a badge is from its place in a row beside a text box (its middle
' level with the text box, its right edge cNOTES_GAP left of it): 0 there.
' Badges are centred in their column, so a narrow badge laid out beside the
' text sits further left than cNOTES_GAP; a badge reaching into the text box or
' right of it is put behind every badge left of it.
Private Function PairGap(ByVal badge As Shape, ByVal textShp As Shape) As Single
    Dim mid As Single
    Dim dy As Single
    mid = badge.Top + badge.Height / 2
    If mid < textShp.Top Then
        dy = textShp.Top - mid
    ElseIf mid > textShp.Top + textShp.Height Then
        dy = mid - (textShp.Top + textShp.Height)
    End If
    PairGap = Abs(badge.Left + badge.Width + cNOTES_GAP - textShp.Left) + dy
    If badge.Left + badge.Width > textShp.Left + 0.5 Then PairGap = PairGap + cNOTES_OVERLAP_PENALTY
End Function

Private Function BadgeMatchesRow(ByVal badge As Shape, ByVal rowId As String) As Boolean
    BadgeMatchesRow = (StrComp(Trim$(badge.TextFrame.TextRange.Text), NotesRowIdLabel(rowId), vbBinaryCompare) = 0)
End Function

' Builds or updates the notes box on one slide and returns its group, or its
' frame when the box is loose (Nothing when the slide is skipped). added counts
' the rows made, repaired the rows that got a lost badge copy or text box back.
' A new box, and a box whose parts are all loose, is never grouped: it is lined
' up in place and nothing on its parts (animation, alt text) is touched. A box
' that is a group stays a group: a whole one is lined up inside it; otherwise
' it is ungrouped and grouped again, and its animation is set again (reapplied
' counts the effects, notKept the ones that could not be carried over: click
' triggers, or a failed restore).
Private Function BuildNotesBox(ByVal sld As Slide, ByVal addMissing As Boolean, ByRef added As Long, _
                               ByRef repaired As Long, ByRef reapplied As Long, ByRef notKept As Long, _
                               ByRef noRoom As Boolean) As Shape
    Dim labels() As String
    Dim badges() As Shape
    Dim n As Long
    Call CollectSlideBadges(sld, labels, badges, n)

    Dim grp As Shape
    Dim frame As Shape
    Dim effects As Collection
    Dim altText As String
    Dim inPlace As Boolean
    Dim grouped As Boolean
    Dim frameColW As Single
    frameColW = -1
    Set effects = New Collection
    Select Case FindNotesBox(sld, grp, frame)
        Case 0
            If n = 0 Then Exit Function
            Set frame = CreateNotesFrame(sld)
            addMissing = True
        Case 1
            If grp Is Nothing Then
                ' Every part is loose: it stays loose (no group is made).
                If frame Is Nothing Then
                    Set frame = CreateNotesFrame(sld)
                    frameColW = PlaceFrameAtParts(sld, frame)
                End If
            Else
                grouped = True
                inPlace = NotesBoxIsWhole(sld, grp, frame, addMissing, labels, n)
                If Not inPlace Then
                    Set effects = UngroupNotesGroups(sld, notKept, altText)
                    Set frame = TopLevelNotesShape(sld, "frame")
                    If frame Is Nothing Then
                        Set frame = CreateNotesFrame(sld)
                        frameColW = PlaceFrameAtParts(sld, frame)
                    End If
                End If
            End If
        Case Else
            Exit Function
    End Select

    ' Rows already there, paired the way the question was worked out
    ' (PairNotesParts); a part that had to give up its row id gets a new one.
    Dim rowBadge As Object
    Dim rowText As Object
    Dim present As Object
    Dim usedIds As Object
    Set rowBadge = CreateObject("Scripting.Dictionary")
    Set rowText = CreateObject("Scripting.Dictionary")
    Set present = CreateObject("Scripting.Dictionary")
    Set usedIds = CreateObject("Scripting.Dictionary")
    Dim parts As Collection
    Dim newIds() As String
    Dim partIdx As Long
    Dim rowId As String
    Set parts = CollectNotesParts(sld)
    Call PairNotesParts(parts, rowBadge, rowText, usedIds, newIds)
    For partIdx = 1 To parts.Count
        If newIds(partIdx) <> "" Then
            parts(partIdx).Tags.Add cNOTES_ROW_TAG, newIds(partIdx)
            repaired = repaired + 1
        End If
    Next partIdx
    Dim rowKey As Variant
    For Each rowKey In rowBadge.Keys
        present(Trim$(rowBadge(rowKey).TextFrame.TextRange.Text)) = True
    Next rowKey

    ' A row that lost a part (its text box or its badge copy was deleted) gets
    ' the part back; the part still there, and any text in it, is kept.
    Dim rowLabel As String
    Dim srcBadge As Shape
    Dim srcIndex As Long
    Dim rowBadgeList As Variant
    For Each rowKey In rowBadge.Keys
        If Not rowText.Exists(rowKey) Then
            rowText.Add rowKey, CreateNotesText(sld, Trim$(rowBadge(rowKey).TextFrame.TextRange.Text), CStr(rowKey))
            repaired = repaired + 1
        End If
    Next rowKey
    ' First the rows whose badge is on the slide, then the rest from any copy in
    ' the box (which the first pass may have just made) or badge on the slide, so every row that can
    ' get its copy gets it in this run and a later run has nothing to repair.
    Dim copyPass As Long
    For copyPass = 1 To 2
        For Each rowKey In rowText.Keys
            If Not rowBadge.Exists(rowKey) Then
                rowLabel = NotesRowIdLabel(CStr(rowKey))
                Set srcBadge = Nothing
                srcIndex = LabelIndex(rowLabel, labels, n)
                If srcIndex >= 0 Then
                    Set srcBadge = badges(srcIndex)
                ElseIf copyPass = 2 And rowBadge.Count > 0 Then
                    rowBadgeList = rowBadge.Items
                    Set srcBadge = rowBadgeList(0)
                ElseIf copyPass = 2 And n > 0 Then
                    Set srcBadge = badges(0)
                End If
                If Not srcBadge Is Nothing Then
                    rowBadge.Add rowKey, CreateNotesBadge(sld, srcBadge, rowLabel, CStr(rowKey))
                    present(rowLabel) = True
                    repaired = repaired + 1
                End If
            End If
        Next rowKey
    Next copyPass

    Dim i As Long
    If addMissing And n > 0 Then
        Dim order() As Long
        order = OrderByLabel(labels, n)
        For i = 0 To n - 1
            If Not present.Exists(labels(order(i))) Then
                rowId = FreeRowId(labels(order(i)), usedIds)
                rowBadge.Add rowId, CreateNotesBadge(sld, badges(order(i)), labels(order(i)), rowId)
                rowText.Add rowId, CreateNotesText(sld, labels(order(i)), rowId)
                present(labels(order(i))) = True
                added = added + 1
            End If
        Next i
    End If

    ' Rows in badge order. Every badge row has its text box by now; a text box
    ' whose badge could not be copied (no badge left to copy from) is laid out
    ' without one, so no description is left out.
    Dim rowCount As Long
    Dim rowLabelArr() As String
    Dim rowBadgeArr() As Shape
    Dim rowTextArr() As Shape
    ReDim rowLabelArr(0 To rowText.Count)
    ReDim rowBadgeArr(0 To rowText.Count)
    ReDim rowTextArr(0 To rowText.Count)
    For Each rowKey In rowText.Keys
        Set rowTextArr(rowCount) = rowText(rowKey)
        If rowBadge.Exists(rowKey) Then
            Set rowBadgeArr(rowCount) = rowBadge(rowKey)
            rowLabelArr(rowCount) = Trim$(rowBadgeArr(rowCount).TextFrame.TextRange.Text)
        Else
            Set rowBadgeArr(rowCount) = Nothing
            rowLabelArr(rowCount) = NotesRowIdLabel(CStr(rowKey))
        End If
        rowCount = rowCount + 1
    Next rowKey
    ' A frame drawn again at the description column was placed for the badge
    ' copies left then; copies made since may widen the badge column, so the
    ' frame moves left by the difference and the descriptions stay put.
    If frameColW >= 0 Then
        Dim finalColW As Single
        For i = 0 To rowCount - 1
            If Not rowBadgeArr(i) Is Nothing Then
                If rowBadgeArr(i).Width > finalColW Then finalColW = rowBadgeArr(i).Width
            End If
        Next i
        frame.Left = frame.Left - (finalColW - frameColW)
        frame.Width = frame.Width + (finalColW - frameColW)
    End If
    noRoom = Not LayoutNotesRows(frame, rowLabelArr, rowBadgeArr, rowTextArr, rowCount)

    If inPlace Then
        Set BuildNotesBox = grp
        Exit Function
    End If
    If Not grouped Then
        Set BuildNotesBox = frame
        Exit Function
    End If
    Set BuildNotesBox = GroupNotesParts(sld)
    If Not BuildNotesBox Is Nothing Then
        If altText <> "" Then BuildNotesBox.AlternativeText = altText
        reapplied = reapplied + effects.Count
        notKept = notKept + RestoreNotesEffects(sld, BuildNotesBox, effects)
    End If
End Function

' Animation on a notes box group is lost when the group is undone (checked in
' PowerPoint), so the main-sequence effects of all the groups are recorded
' before any is undone, in sequence order: index, effect type, trigger,
' duration, delay, exit, direction. Effects in a click-trigger sequence that
' animate a group or are started by clicking it are counted in notKept.
Private Sub RecordNotesEffects(ByVal sld As Slide, ByVal groups As Collection, ByVal effects As Collection, _
                               ByRef notKept As Long)
    If groups.Count = 0 Then Exit Sub
    Dim groupIds As Object
    Set groupIds = CreateObject("Scripting.Dictionary")
    Dim grp As Shape
    For Each grp In groups
        groupIds(CStr(grp.Id)) = True
    Next grp

    On Error Resume Next
    Dim ms As Sequence
    Set ms = sld.TimeLine.MainSequence
    ' Ids are read into a variable first: under Resume Next a failing If
    ' condition would run the If body.
    Dim i As Long
    Dim dirValue As Long
    Dim effShapeId As String
    Dim trigId As String
    For i = 1 To ms.Count
        effShapeId = ""
        effShapeId = CStr(ms(i).Shape.Id)
        If groupIds.Exists(effShapeId) Then
            dirValue = -1
            dirValue = ms(i).EffectParameters.Direction
            Err.Clear
            effects.Add Array(i, ms(i).EffectType, ms(i).Timing.TriggerType, ms(i).Timing.Duration, _
                              ms(i).Timing.TriggerDelayTime, ms(i).Exit, dirValue)
            ' A setting that could not be read leaves the effect unrecorded; it
            ' is lost with the group, so it is counted, not skipped silently.
            If Err.Number <> 0 Then notKept = notKept + 1
            Err.Clear
        End If
    Next i

    Dim seqIdx As Long
    Dim seq As Sequence
    For seqIdx = 1 To sld.TimeLine.InteractiveSequences.Count
        Set seq = sld.TimeLine.InteractiveSequences(seqIdx)
        For i = 1 To seq.Count
            effShapeId = ""
            effShapeId = CStr(seq(i).Shape.Id)
            trigId = ""
            trigId = CStr(seq(i).Timing.TriggerShape.Id)
            If groupIds.Exists(effShapeId) Or groupIds.Exists(trigId) Then notKept = notKept + 1
        Next i
    Next seqIdx
End Sub

' Puts the recorded effects back on the new group, in sequence order; returns
' how many could not be put back as recorded (not added, or its place or a
' setting did not take). An effect that could not be added moves every later
' one up by one place, as it would have been missing from the sequence. Once
' one is added but cannot be put in its place, the places of the later ones
' cannot be trusted either, so they are counted too.
Private Function RestoreNotesEffects(ByVal sld As Slide, ByVal grp As Shape, ByVal effects As Collection) As Long
    Dim rec As Variant
    Dim eff As Effect
    Dim target As Long
    Dim missingSoFar As Long
    Dim misplaced As Boolean
    Dim settled As Boolean
    Dim idxNow As Long
    Dim trigNow As Long
    For Each rec In effects
        target = rec(0) - missingSoFar
        On Error Resume Next
        Set eff = Nothing
        Set eff = sld.TimeLine.MainSequence.AddEffect(grp, rec(1), msoAnimateLevelNone, rec(2), target)
        If eff Is Nothing Then
            missingSoFar = missingSoFar + 1
            RestoreNotesEffects = RestoreNotesEffects + 1
        Else
            Err.Clear
            ' AddEffect puts the effect last when the index equals the count
            ' (checked in PowerPoint), so it is moved to its place.
            If eff.Index <> target Then eff.MoveTo target
            eff.Timing.Duration = rec(3)
            eff.Timing.TriggerDelayTime = rec(4)
            eff.Exit = rec(5)
            If rec(6) >= 0 Then eff.EffectParameters.Direction = rec(6)
            settled = (Err.Number = 0)
            ' Read back into a variable: under Resume Next a failing read
            ' would leave settled as it was.
            idxNow = -1
            idxNow = eff.Index
            trigNow = -1
            trigNow = eff.Timing.TriggerType
            If idxNow <> target Then misplaced = True
            If settled Then settled = (idxNow = target And trigNow = rec(2) And Not misplaced)
            If Not settled Then RestoreNotesEffects = RestoreNotesEffects + 1
        End If
        On Error GoTo 0
    Next rec
End Function

Private Function TopLevelNotesShape(ByVal sld As Slide, ByVal role As String) As Shape
    Dim shp As Shape
    For Each shp In sld.Shapes
        If NotesRole(shp) = role Then
            Set TopLevelNotesShape = shp
            Exit Function
        End If
    Next shp
End Function

' Frame in the right 30%: under the PL Tools title divider when there is one.
Private Function CreateNotesFrame(ByVal sld As Slide) As Shape
    Dim slideW As Single
    slideW = sld.Parent.PageSetup.SlideWidth
    Dim leftPos As Single
    Dim topPos As Single
    leftPos = slideW * cNOTES_LEFT_RATIO
    Dim dividerY As Single
    dividerY = FindTitleSeparatorY(sld)
    If dividerY >= 0 Then
        topPos = dividerY + cNOTES_BELOW_DIVIDER
    Else
        topPos = cNOTES_MARGIN
    End If

    Dim shp As Shape
    Set shp = sld.Shapes.AddShape(msoShapeRectangle, leftPos, topPos, slideW - cNOTES_MARGIN - leftPos, 2 * cNOTES_PAD)
    shp.Name = "PL_NotesFrame"
    shp.Tags.Add cNOTES_TAG, "frame"
    shp.Fill.Visible = msoFalse
    shp.Line.Visible = msoTrue
    shp.Line.ForeColor.RGB = RGB(0, 0, 0)
    shp.Line.Weight = cNOTES_LINE_WEIGHT
    shp.Line.DashStyle = msoLineSolid
    shp.Shadow.Visible = msoFalse
    Set CreateNotesFrame = shp
End Function

' A copy of a slide badge for a notes row: same shape, size, colors and text.
Private Function CreateNotesBadge(ByVal sld As Slide, ByVal src As Shape, ByVal label As String, ByVal rowId As String) As Shape
    Dim shapeType As Long
    shapeType = msoShapeOval
    On Error Resume Next
    shapeType = src.AutoShapeType
    If shapeType <> msoShapeRoundedRectangle Then shapeType = msoShapeOval
    On Error GoTo 0

    Dim shp As Shape
    Set shp = sld.Shapes.AddShape(shapeType, 0, 0, src.Width, src.Height)
    shp.Name = "PL_NotesBadge_" & label
    shp.Tags.Add cNOTES_TAG, "badge"
    shp.Tags.Add cNOTES_ROW_TAG, rowId
    If shapeType = msoShapeRoundedRectangle Then
        On Error Resume Next
        shp.Adjustments(1) = src.Adjustments(1)
        On Error GoTo 0
    End If
    shp.Line.Visible = msoFalse
    shp.Shadow.Visible = msoFalse
    shp.Fill.Visible = msoTrue
    shp.Fill.Solid
    shp.Fill.ForeColor.RGB = src.Fill.ForeColor.RGB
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
            .Font.Name = src.TextFrame.TextRange.Font.Name
            .Font.Bold = msoTrue
            .Font.Size = src.TextFrame.TextRange.Font.Size
            .Font.Color.RGB = src.TextFrame.TextRange.Font.Color.RGB
        End With
    End With
    Set CreateNotesBadge = shp
End Function

' An empty description box in the company fonts (Apply Font settings), 11 pt.
Private Function CreateNotesText(ByVal sld As Slide, ByVal label As String, ByVal rowId As String) As Shape
    Dim shp As Shape
    Set shp = sld.Shapes.AddTextbox(msoTextOrientationHorizontal, 0, 0, 100, 20)
    shp.Name = "PL_NotesText_" & label
    shp.Tags.Add cNOTES_TAG, "text"
    shp.Tags.Add cNOTES_ROW_TAG, rowId
    With shp.TextFrame
        .WordWrap = msoTrue
        .AutoSize = ppAutoSizeShapeToFitText
        .MarginLeft = 2
        .MarginRight = 2
        .MarginTop = 1
        .MarginBottom = 1
        .VerticalAnchor = msoAnchorTop
        With .TextRange
            .Text = ""
            .ParagraphFormat.Alignment = ppAlignLeft
            .Font.Size = cNOTES_FONT_SIZE
            .Font.Bold = msoFalse
            .Font.Color.RGB = RGB(0, 0, 0)
            .Font.Name = TemplateKoreanFont()
            .Font.NameFarEast = TemplateKoreanFont()
            .Font.NameAscii = TemplateEnglishFont()
            .Font.NameOther = TemplateEnglishFont()
        End With
    End With
    Set CreateNotesText = shp
End Function

' Rows top to bottom inside the frame; the frame keeps its place and width and
' takes the rows' height. Badges are centered in a column as wide as the widest
' badge, so every text box starts at the same left edge with the same width.
' A frame too narrow for cNOTES_MIN_TEXT_WIDTH widens, and moves left to stay
' on the slide. A text box shorter than its badge is centered on it; a taller
' one (a wrapped description) pushes the next row down. rowBadges(i) may be
' Nothing (a row whose badge copy could not be made). Returns False when the
' text column does not fit on the slide (a badge copy too wide), so the user
' is told; the descriptions are kept and laid out anyway.
Private Function LayoutNotesRows(ByVal frame As Shape, ByRef rowLabels() As String, ByRef rowBadges() As Shape, _
                                 ByRef rowTexts() As Shape, ByVal rowCount As Long) As Boolean
    Dim i As Long
    Dim colW As Single
    For i = 0 To rowCount - 1
        If Not rowBadges(i) Is Nothing Then
            If rowBadges(i).Width > colW Then colW = rowBadges(i).Width
        End If
    Next i

    Dim needW As Single
    Dim slideW As Single
    needW = 2 * cNOTES_PAD + colW + cNOTES_GAP + cNOTES_MIN_TEXT_WIDTH
    slideW = frame.Parent.Parent.PageSetup.SlideWidth
    If frame.Width < needW Then frame.Width = needW
    If frame.Width > slideW Then frame.Width = slideW
    If frame.Left + frame.Width > slideW Then frame.Left = slideW - frame.Width
    If frame.Left < 0 Then frame.Left = 0

    Dim leftEdge As Single
    Dim textLeft As Single
    Dim w As Single
    Dim y As Single
    leftEdge = frame.Left + cNOTES_PAD
    textLeft = leftEdge + colW + cNOTES_GAP
    w = frame.Left + frame.Width - cNOTES_PAD - textLeft
    ' A badge stretched nearly as wide as the slide leaves no room inside the
    ' frame: the text keeps its minimum width (it runs past the frame) rather
    ' than getting a width PowerPoint refuses.
    If w < cNOTES_MIN_TEXT_WIDTH Then w = cNOTES_MIN_TEXT_WIDTH
    y = frame.Top + cNOTES_PAD

    If rowCount > 0 Then
        Dim order() As Long
        order = OrderByLabel(rowLabels, rowCount)
        Dim b As Shape
        Dim t As Shape
        Dim h As Single
        Dim bH As Single
        Dim rowH As Single
        For i = 0 To rowCount - 1
            Set b = rowBadges(order(i))
            Set t = rowTexts(order(i))
            bH = 0
            If Not b Is Nothing Then
                b.Left = leftEdge + (colW - b.Width) / 2
                b.Top = y
                bH = b.Height
            End If
            t.Left = textLeft
            t.Width = w
            h = t.Height
            If h < bH Then
                t.Top = y + (bH - h) / 2
                rowH = bH
            Else
                t.Top = y
                rowH = h
            End If
            y = y + rowH + cNOTES_ROW_GAP
        Next i
        y = y - cNOTES_ROW_GAP
    End If
    frame.Height = y + cNOTES_PAD - frame.Top
    LayoutNotesRows = (textLeft + w <= slideW + 0.5)
End Function

' A frame drawn again for rows still on the slide goes where those rows are
' (the box may have been moved or narrowed), not to the place a new box gets:
' from the description column (its left edge less the badge column, and its
' right edge), or from the badge copies when no description is left (then no
' wider than the room to the slide's right margin); never above the slide.
' Returns the badge column width used for a frame placed at the descriptions
' (BuildNotesBox corrects it once the badge copies are made), otherwise -1.
Private Function PlaceFrameAtParts(ByVal sld As Slide, ByVal frame As Shape) As Single
    PlaceFrameAtParts = -1
    Dim shp As Shape
    Dim haveText As Boolean
    Dim haveBadge As Boolean
    Dim textLeft As Single
    Dim textRight As Single
    Dim badgeLeft As Single
    Dim colW As Single
    Dim minTop As Single
    For Each shp In sld.Shapes
        Select Case NotesRole(shp)
            Case "text"
                If Not haveText Then
                    textLeft = shp.Left
                    textRight = shp.Left + shp.Width
                Else
                    If shp.Left < textLeft Then textLeft = shp.Left
                    If shp.Left + shp.Width > textRight Then textRight = shp.Left + shp.Width
                End If
                If (Not haveText And Not haveBadge) Or shp.Top < minTop Then minTop = shp.Top
                haveText = True
            Case "badge"
                If Not haveBadge Or shp.Left < badgeLeft Then badgeLeft = shp.Left
                If shp.Width > colW Then colW = shp.Width
                If (Not haveText And Not haveBadge) Or shp.Top < minTop Then minTop = shp.Top
                haveBadge = True
        End Select
    Next shp
    If haveText Then
        frame.Left = textLeft - cNOTES_GAP - colW - cNOTES_PAD
        frame.Width = textRight + cNOTES_PAD - frame.Left
        PlaceFrameAtParts = colW
    ElseIf haveBadge Then
        frame.Left = badgeLeft - cNOTES_PAD
        Dim room As Single
        room = sld.Parent.PageSetup.SlideWidth - cNOTES_MARGIN - frame.Left
        If room > 0 And frame.Width > room Then frame.Width = room
    Else
        Exit Function
    End If
    frame.Top = minTop - cNOTES_PAD
    If frame.Top < 0 Then frame.Top = 0
End Function

' Top of the slide's loose notes box: the highest of its top-level parts.
Private Function NotesBoxTop(ByVal sld As Slide) As Single
    Dim shp As Shape
    Dim found As Boolean
    For Each shp In sld.Shapes
        Select Case NotesRole(shp)
            Case "frame", "badge", "text"
                If Not found Or shp.Top < NotesBoxTop Then NotesBoxTop = shp.Top
                found = True
        End Select
    Next shp
End Function

' Every notes part at the top level of the slide (frame, rows, and any part
' left without its partner), or Nothing when there is none.
Private Function NotesPartsRange(ByVal sld As Slide) As ShapeRange
    Dim positions() As Variant
    Dim partCount As Long
    ReDim positions(0 To sld.Shapes.Count)
    Dim shp As Shape
    For Each shp In sld.Shapes
        Select Case NotesRole(shp)
            Case "frame", "badge", "text"
                positions(partCount) = shp.ZOrderPosition
                partCount = partCount + 1
        End Select
    Next shp
    If partCount = 0 Then Exit Function
    ReDim Preserve positions(0 To partCount - 1)
    Set NotesPartsRange = sld.Shapes.Range(positions)
End Function

' Groups every notes part on the slide into PL_NotesBox again. Only for a box
' that was a group (BuildNotesBox); a new or loose box is never grouped.
Private Function GroupNotesParts(ByVal sld As Slide) As Shape
    Dim parts As ShapeRange
    Set parts = NotesPartsRange(sld)
    If parts Is Nothing Then Exit Function
    If parts.Count < 2 Then Exit Function

    Dim grp As Shape
    Set grp = parts.Group
    grp.Name = cNOTES_GROUP_NAME
    grp.Tags.Add cNOTES_TAG, "group"
    Set GroupNotesParts = grp
End Function

' =====================================================================
' Highlight box (Manual > Add Highlight Box)
' =====================================================================
' A rectangle outline in the badge color, 1.5 pt, no fill, in the middle of the
' slide being viewed; it is selected so it can be moved and resized at once.
Public Sub AddHighlightBox()
    Const cRoutine As String = "AddHighlightBox"
    On Error GoTo ErrHandler

    If Presentations.Count = 0 Then
        PL_MsgBox "No presentation is currently open.", vbExclamation, "Highlight Box"
        Exit Sub
    End If

    Dim win As DocumentWindow
    Set win = ActiveWindow
    Dim sld As Slide
    On Error Resume Next
    Set sld = win.View.Slide
    On Error GoTo ErrHandler
    If sld Is Nothing Then
        PL_MsgBox "Open a slide in Normal view, then add the highlight box.", vbExclamation, "Highlight Box"
        Exit Sub
    End If

    Dim slideW As Single
    Dim slideH As Single
    slideW = sld.Parent.PageSetup.SlideWidth
    slideH = sld.Parent.PageSetup.SlideHeight
    Dim w As Single
    Dim h As Single
    w = slideW * cHIGHLIGHT_WIDTH_RATIO
    h = slideH * cHIGHLIGHT_HEIGHT_RATIO

    PL_BeginUndoEntry
    Dim shp As Shape
    Set shp = sld.Shapes.AddShape(msoShapeRectangle, (slideW - w) / 2, (slideH - h) / 2, w, h)
    shp.Name = cHIGHLIGHT_NAME
    shp.Tags.Add cHIGHLIGHT_TAG, "1"
    shp.Fill.Visible = msoFalse
    shp.Line.Visible = msoTrue
    shp.Line.ForeColor.RGB = Settings_HexToRGB(Settings_GetBadgeFillColor())
    shp.Line.Weight = cHIGHLIGHT_WEIGHT
    shp.Line.DashStyle = msoLineSolid
    shp.Shadow.Visible = msoFalse

    On Error Resume Next
    shp.Select msoTrue
    On Error GoTo ErrHandler
    PL_ReportResult "Highlight box"
    Exit Sub

ErrHandler:
    PL_MsgBox "Error #" & Err.Number & vbCrLf & Err.Description, vbCritical, cRoutine
End Sub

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
        PL_MsgBox "Add Title was canceled by the user." & vbCrLf & _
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
    If NotesRole(shp) <> "" Then Exit Function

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
    If NotesRole(shp) <> "" Then Exit Function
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
    ' A loose notes box goes or stays as one, by its top, as a grouped one does.
    Select Case NotesRole(shp)
        Case "frame", "badge", "text"
            If NotesBoxTop(shp.Parent) < cutoffY Then Exit Function
    End Select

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
