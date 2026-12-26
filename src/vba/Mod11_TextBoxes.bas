Attribute VB_Name = "Mod11_TextBoxes"
Option Explicit

' =====================================================================
' PL Tools tab > Adjust: Merge Text, Split Text
' =====================================================================
' Merge Text: the text of the selected text boxes goes into the top one, from
' top to bottom (boxes side by side: left to right), each keeping its format or,
' from the arrow menu, all in the format of the top box. The others are deleted.
' Split Text: a text box is cut where the text size changes; lines of the same
' size in a row stay together. When all lines have one size, every paragraph
' gets its own box. The text stays where it is on the slide.
'
' Only plain text boxes: not placeholders, other shapes, boxes in a group or PL
' Tools boxes (badges, notes box, title ...), which would lose their role.
'
' Splitting works on copies of the box, cut down to their part, so every format
' survives. Merging has no such way short of the clipboard (which would lose
' what the user copied), so CopyFont and CopyParagraphFormat list the formats.

Private Const cMERGE_TITLE As String = "Merge Text"
Private Const cSPLIT_TITLE As String = "Split Text"
Private Const cSIZE_TOLERANCE As Single = 0.05!
Private Const cONLY_TEXT_BOXES As String = "Only plain text boxes work here: not other shapes, placeholders (such as the slide " & _
    "title), boxes inside a group or PL Tools boxes. Nothing was changed."

' =====================================================================
' Merge
' =====================================================================
Public Sub MergeTextBoxes(ByVal oneFormat As Boolean)
    Const cRoutine As String = "MergeTextBoxes"
    On Error GoTo ErrHandler

    Dim boxes As Collection
    Dim problem As String
    Set boxes = SelectedTextBoxes(problem)
    If problem = "" And boxes.Count < 2 Then problem = "Select two or more text boxes first."
    Dim box As Shape
    If problem = "" Then
        For Each box In boxes
            If HasEquation(box) Then problem = "A text box with an equation cannot be merged. Nothing was changed."
        Next box
    End If
    If problem <> "" Then
        PL_MsgBox problem, vbExclamation, cMERGE_TITLE
        Exit Sub
    End If

    ' The top box that has text takes the rest; empty boxes just go.
    Dim sources As Collection
    Set sources = InReadingOrder(boxes)
    If sources.Count = 0 Then
        PL_MsgBox "The selected text boxes are empty.", vbExclamation, cMERGE_TITLE
        Exit Sub
    End If
    Dim target As Shape
    Set target = sources(1)

    Dim lostEffects As Long
    Dim boxWidth As Single
    Dim wraps As Boolean
    For Each box In boxes
        If box.Id <> target.Id Then
            If HasEffectOrAction(box) Then lostEffects = lostEffects + 1
        End If
        If box.TextFrame2.WordWrap And box.TextFrame2.HasText Then
            wraps = True
            If box.Width > boxWidth Then boxWidth = box.Width
        End If
    Next box

    Dim changing As Boolean
    changing = True
    PL_BeginUndoEntry
    PL_FreezeRedraw True
    ' With only one box that has text, the empty ones go and nothing else changes.
    If sources.Count > 1 Then
        For Each box In sources
            Call StopShrinkingText(box)
        Next box
        ' Before the text goes in: a box that does not wrap would grow to the
        ' length of the longest paragraph.
        If wraps Then
            target.TextFrame2.WordWrap = msoTrue
            If boxWidth > target.Width Then target.Width = boxWidth
        End If
        Call JoinTexts(target, sources, oneFormat)
        Call GrowToText(target)
    End If

    Dim i As Long
    For i = boxes.Count To 1 Step -1
        If boxes(i).Id <> target.Id Then boxes(i).Delete
    Next i
    PL_FreezeRedraw False
    Call SelectShape(target, True)
    PL_ReportResult "Text merged"
    If lostEffects > 0 Then
        PL_MsgBox "Merged. " & lostEffects & " of the merged text boxes had an animation or a click action, which is gone with " & _
                  "the box. Use Undo (Ctrl+Z) to take the merge back.", vbInformation, cMERGE_TITLE
    End If
    Exit Sub

ErrHandler:
    Dim errText As String
    errText = "Error #" & Err.Number & vbCrLf & Err.Description
    If changing Then errText = errText & vbCrLf & vbCrLf & "Use Undo (Ctrl+Z) to take back what was changed."
    PL_FreezeRedraw False
    PL_MsgBox errText, vbCritical, cRoutine
End Sub

' Puts the text of all sources (the first is the target itself) into the target,
' then sets the formats by character position: added text takes over the format
' of the character before it, so no format is set before all text is in.
' A highlight cannot be taken off again, only by emptying the box. So with one in
' the target its text is put in anew as well, read from a copy of the box; also
' for one format, which must not be read from the text it is written to.
Private Sub JoinTexts(ByVal target As Shape, ByVal sources As Collection, ByVal oneFormat As Boolean)
    On Error GoTo RemoveCopy
    Dim parts As Collection
    Set parts = New Collection
    Dim targetCopy As Shape
    If oneFormat Or HasHighlight(target.TextFrame2.TextRange) Then
        Set targetCopy = target.Duplicate()(1)
        parts.Add targetCopy
    Else
        parts.Add target
    End If
    Dim i As Long
    For i = 2 To sources.Count
        parts.Add sources(i)
    Next i

    Dim offset() As Long
    ReDim offset(1 To parts.Count)
    Dim allText As String
    For i = 1 To parts.Count
        If i > 1 Then allText = allText & vbCr
        offset(i) = Len(allText)
        allText = allText & parts(i).TextFrame2.TextRange.Text
    Next i
    If targetCopy Is Nothing Then
        target.TextFrame2.TextRange.InsertAfter Mid$(allText, offset(2))
    Else
        target.TextFrame2.DeleteText
        target.TextFrame2.TextRange.InsertAfter allText
    End If
    If target.TextFrame2.TextRange.Length <> Len(allText) Then
        Err.Raise vbObjectError + 1, , "The text could not be added in full."
    End If

    If oneFormat Then
        With parts(1).TextFrame2.TextRange
            Call CopyFont(.Characters(1, 1).Font, target.TextFrame2.TextRange.Font)
            Call CopyParagraphFormat(.Paragraphs(1).ParagraphFormat, target.TextFrame2.TextRange.ParagraphFormat)
        End With
    End If
    For i = 1 To parts.Count
        If parts(i).Id <> target.Id Then
            If Not oneFormat Then Call CopyTextFormats(parts(i).TextFrame2.TextRange, target.TextFrame2.TextRange, offset(i))
            Call CopyLinks(parts(i).TextFrame.TextRange, target.TextFrame.TextRange, offset(i))
        End If
    Next i
    If Not targetCopy Is Nothing Then targetCopy.Delete
    Exit Sub

RemoveCopy:
    Dim errNumber As Long
    Dim errText As String
    errNumber = Err.Number
    errText = Err.Description
    On Error Resume Next
    If Not targetCopy Is Nothing Then targetCopy.Delete
    On Error GoTo 0
    Err.Raise errNumber, , errText
End Sub

Private Sub CopyTextFormats(ByVal src As TextRange2, ByVal dst As TextRange2, ByVal offset As Long)
    Dim i As Long
    Dim part As TextRange2
    ' By number, so that an empty paragraph gets its format as well. An empty one at
    ' the end is not counted in src.Paragraphs; it takes the format of the last one.
    Dim parasBefore As Long
    If offset > 0 Then parasBefore = CountParagraphMarks(Left$(dst.Text, offset))
    For i = 1 To CountParagraphMarks(src.Text) + 1
        If parasBefore + i <= dst.Paragraphs.Count Then
            Call CopyParagraphFormat(src.Paragraphs(IIf(i > src.Paragraphs.Count, src.Paragraphs.Count, i)).ParagraphFormat, _
                                     dst.Paragraphs(parasBefore + i).ParagraphFormat)
            If i > src.Paragraphs.Count Then Call CopyFont(src.Runs(src.Runs.Count).Font, dst.Paragraphs(parasBefore + i).Font)
        End If
    Next i
    For i = 1 To src.Runs.Count
        Set part = src.Runs(i)
        Call CopyFont(part.Font, dst.Characters(offset + part.Start, part.Length).Font)
    Next i
End Sub

Private Function CountParagraphMarks(ByVal s As String) As Long
    CountParagraphMarks = Len(s) - Len(Replace(s, vbCr, ""))
End Function

' Links are only in the older TextRange.
Private Sub CopyLinks(ByVal src As TextRange, ByVal dst As TextRange, ByVal offset As Long)
    Dim linkRun As TextRange
    Dim linkCopy As TextRange
    For Each linkRun In src.Runs
        If linkRun.ActionSettings(ppMouseClick).Action = ppActionHyperlink Then
            Set linkCopy = dst.Characters(offset + linkRun.Start, linkRun.Length)
            With linkRun.ActionSettings(ppMouseClick).Hyperlink
                linkCopy.ActionSettings(ppMouseClick).Hyperlink.Address = .Address
                If .SubAddress <> "" Then linkCopy.ActionSettings(ppMouseClick).Hyperlink.SubAddress = .SubAddress
                If .ScreenTip <> "" Then linkCopy.ActionSettings(ppMouseClick).Hyperlink.ScreenTip = .ScreenTip
            End With
        End If
    Next linkRun
End Sub

Private Function HasHighlight(ByVal tr As TextRange2) As Boolean
    Dim i As Long
    For i = 1 To tr.Runs.Count
        If IsSetColor(tr.Runs(i).Font.Highlight) Then HasHighlight = True
    Next i
End Function

' A highlight that is not there reads as msoColorTypeMixed.
Private Function IsSetColor(ByVal clr As Object) As Boolean
    IsSetColor = (clr.Type = msoColorTypeRGB Or clr.Type = msoColorTypeScheme)
End Function

Private Sub CopyFont(ByVal src As Font2, ByVal dst As Font2)
    dst.Name = src.Name
    dst.NameFarEast = src.NameFarEast
    dst.NameComplexScript = src.NameComplexScript
    dst.Size = src.Size
    dst.Bold = src.Bold
    dst.Italic = src.Italic
    dst.UnderlineStyle = src.UnderlineStyle
    dst.Strike = src.Strike
    dst.Caps = src.Caps
    dst.BaselineOffset = src.BaselineOffset
    dst.Spacing = src.Spacing
    If src.Fill.Visible Then
        Call CopyColor(src.Fill.ForeColor, dst.Fill.ForeColor)
        If src.Fill.Type = msoFillSolid Then dst.Fill.Transparency = src.Fill.Transparency
    Else
        dst.Fill.Visible = msoFalse
    End If
    If src.Line.Visible Then
        dst.Line.Visible = msoTrue
        Call CopyColor(src.Line.ForeColor, dst.Line.ForeColor)
        dst.Line.Weight = src.Line.Weight
    ElseIf dst.Line.Visible Then
        dst.Line.Visible = msoFalse
    End If
    If src.Shadow.Visible Then
        dst.Shadow.Visible = msoTrue
        dst.Shadow.OffsetX = src.Shadow.OffsetX
        dst.Shadow.OffsetY = src.Shadow.OffsetY
        dst.Shadow.Blur = src.Shadow.Blur
        Call CopyColor(src.Shadow.ForeColor, dst.Shadow.ForeColor)
        dst.Shadow.Transparency = src.Shadow.Transparency
    ElseIf dst.Shadow.Visible Then
        dst.Shadow.Visible = msoFalse
    End If
    If IsSetColor(src.Highlight) Then Call CopyColor(src.Highlight, dst.Highlight)
End Sub

' A theme color stays a theme color, so it follows a later theme change. Object:
' these are Office's ColorFormat, not PowerPoint's type of the same name.
Private Sub CopyColor(ByVal src As Object, ByVal dst As Object)
    If src.Type = msoColorTypeScheme And src.ObjectThemeColor > 0 Then
        dst.ObjectThemeColor = src.ObjectThemeColor
        If src.TintAndShade <> 0 Then dst.TintAndShade = src.TintAndShade
        If src.Brightness <> 0 Then dst.Brightness = src.Brightness
    Else
        dst.RGB = src.RGB
    End If
End Sub

Private Sub CopyParagraphFormat(ByVal src As ParagraphFormat2, ByVal dst As ParagraphFormat2)
    dst.IndentLevel = src.IndentLevel
    dst.Alignment = src.Alignment
    dst.LineRuleWithin = src.LineRuleWithin
    dst.SpaceWithin = src.SpaceWithin
    dst.LineRuleBefore = src.LineRuleBefore
    dst.SpaceBefore = src.SpaceBefore
    dst.LineRuleAfter = src.LineRuleAfter
    dst.SpaceAfter = src.SpaceAfter
    dst.Bullet.Visible = src.Bullet.Visible
    If src.Bullet.Visible Then
        If src.Bullet.Type = msoBulletNumbered Then
            dst.Bullet.Type = msoBulletNumbered
            dst.Bullet.Style = src.Bullet.Style
            dst.Bullet.StartValue = src.Bullet.StartValue
        ElseIf src.Bullet.Type = msoBulletUnnumbered Then
            dst.Bullet.Type = msoBulletUnnumbered
            dst.Bullet.Character = src.Bullet.Character
            dst.Bullet.UseTextFont = src.Bullet.UseTextFont
            If Not src.Bullet.UseTextFont Then dst.Bullet.Font.Name = src.Bullet.Font.Name
        End If
        dst.Bullet.RelativeSize = src.Bullet.RelativeSize
        dst.Bullet.UseTextColor = src.Bullet.UseTextColor
        If Not src.Bullet.UseTextColor Then Call CopyColor(src.Bullet.Font.Fill.ForeColor, dst.Bullet.Font.Fill.ForeColor)
    End If
    ' After the bullet, which brings its own indents.
    dst.LeftIndent = src.LeftIndent
    dst.FirstLineIndent = src.FirstLineIndent
    dst.RightIndent = src.RightIndent
End Sub

' The boxes with text, top to bottom by the first line of their text. Boxes whose
' first line is level with that of the topmost one left go left to right.
Private Function InReadingOrder(ByVal boxes As Collection) As Collection
    Dim rest As Collection
    Set rest = New Collection
    Dim box As Shape
    For Each box In boxes
        If box.TextFrame2.HasText Then rest.Add box
    Next box

    Dim ordered As Collection
    Set ordered = New Collection
    Dim row As Collection
    Dim i As Long
    Dim best As Long
    Dim rowTop As Single
    Dim rowBottom As Single
    Do While rest.Count > 0
        best = 1
        For i = 2 To rest.Count
            If FirstLineTop(rest(i)) < FirstLineTop(rest(best)) Then best = i
        Next i
        rowTop = FirstLineTop(rest(best))
        rowBottom = FirstLineBottom(rest(best).TextFrame2.TextRange.Paragraphs(1))
        Set row = New Collection
        row.Add rest(best)
        rest.Remove best
        For i = rest.Count To 1 Step -1
            If IsLevel(rest(i), rowTop, rowBottom) Then
                row.Add rest(i)
                rest.Remove i
            End If
        Next i
        Do While row.Count > 0
            best = 1
            For i = 2 To row.Count
                If row(i).Left < row(best).Left Then best = i
            Next i
            ordered.Add row(best)
            row.Remove best
        Loop
    Loop
    Set InReadingOrder = ordered
End Function

' The middle of one of the two first lines lies within the other line.
Private Function IsLevel(ByVal box As Shape, ByVal rowTop As Single, ByVal rowBottom As Single) As Boolean
    Dim lineTop As Single
    Dim lineBottom As Single
    lineTop = FirstLineTop(box)
    lineBottom = FirstLineBottom(box.TextFrame2.TextRange.Paragraphs(1))
    IsLevel = (lineTop < (rowTop + rowBottom) / 2!) Or ((lineTop + lineBottom) / 2! < rowBottom)
End Function

Private Function FirstLineTop(ByVal box As Shape) As Single
    FirstLineTop = box.TextFrame2.TextRange.Paragraphs(1).Lines(1).BoundTop
End Function

' =====================================================================
' Split
' =====================================================================
Public Sub SplitTextBoxes()
    Const cRoutine As String = "SplitTextBoxes"
    On Error GoTo ErrHandler

    Dim boxes As Collection
    Dim problem As String
    Set boxes = SelectedTextBoxes(problem)
    If problem = "" And boxes.Count = 0 Then problem = "Select a text box with two or more lines first."
    Dim box As Shape
    If problem = "" Then
        For Each box In boxes
            If Abs(box.Rotation) > 0.01! Or box.TextFrame2.Orientation <> msoTextOrientationHorizontal _
               Or box.TextFrame2.Column.Number > 1 Then
                problem = "A text box that is rotated, has vertical text or has columns cannot be split. Nothing was changed."
            End If
        Next box
    End If
    If problem <> "" Then
        PL_MsgBox problem, vbExclamation, cSPLIT_TITLE
        Exit Sub
    End If

    ' Boxes with one part only are left alone.
    Dim splitBoxes As Collection
    Dim splitParts As Collection
    Dim parts As Collection
    Dim animated As Boolean
    Set splitBoxes = New Collection
    Set splitParts = New Collection
    For Each box In boxes
        Set parts = TextParts(box.TextFrame2.TextRange)
        If parts.Count > 1 Then
            splitBoxes.Add box
            splitParts.Add parts
            If HasEffectOrAction(box) Then animated = True
        End If
    Next box
    If splitBoxes.Count = 0 Then
        PL_MsgBox "There is only one paragraph, so there is nothing to split. (Shift+Enter starts a new line, not a new " & _
                  "paragraph.)", vbExclamation, cSPLIT_TITLE
        Exit Sub
    End If

    Dim changing As Boolean
    changing = True
    PL_BeginUndoEntry
    PL_FreezeRedraw True
    Dim pieces As Collection
    Set pieces = New Collection
    Dim i As Long
    For i = 1 To splitBoxes.Count
        Call SplitOneBox(splitBoxes(i), splitParts(i), pieces)
    Next i
    PL_FreezeRedraw False
    For i = 1 To pieces.Count
        Call SelectShape(pieces(i), i = 1)
    Next i
    PL_ReportResult "Text split"
    If animated Then
        PL_MsgBox "Split. The text box had an animation or a click action; check in the Animation Pane that the new boxes do what " & _
                  "you want.", vbInformation, cSPLIT_TITLE
    End If
    Exit Sub

ErrHandler:
    Dim errText As String
    errText = "Error #" & Err.Number & vbCrLf & Err.Description
    If changing Then errText = errText & vbCrLf & vbCrLf & "Use Undo (Ctrl+Z) to take back what was changed."
    PL_FreezeRedraw False
    PL_MsgBox errText, vbCritical, cRoutine
End Sub

' The parts to split into: Array(first paragraph, last paragraph). Empty
' paragraphs between two parts belong to neither.
Private Function TextParts(ByVal tr As TextRange2) As Collection
    Dim bySize As Collection
    Dim byParagraph As Collection
    Set bySize = New Collection
    Set byParagraph = New Collection
    Dim i As Long
    Dim size As Single
    Dim partSize As Single
    Dim firstPara As Long
    Dim lastPara As Long
    For i = 1 To tr.Paragraphs.Count
        If Not IsBlankText(tr.Paragraphs(i).Text) Then
            byParagraph.Add Array(i, i)
            size = LargestSize(tr.Paragraphs(i))
            If firstPara > 0 And Abs(size - partSize) > cSIZE_TOLERANCE Then
                bySize.Add Array(firstPara, lastPara)
                firstPara = 0
            End If
            If firstPara = 0 Then firstPara = i
            partSize = size
            lastPara = i
        End If
    Next i
    If firstPara > 0 Then bySize.Add Array(firstPara, lastPara)
    If bySize.Count > 1 Then
        Set TextParts = bySize
    Else
        Set TextParts = byParagraph
    End If
End Function

Private Function LargestSize(ByVal para As TextRange2) As Single
    Dim i As Long
    For i = 1 To para.Runs.Count
        If Not IsBlankText(para.Runs(i).Text) Then
            If para.Runs(i).Font.Size > LargestSize Then LargestSize = para.Runs(i).Font.Size
        End If
    Next i
End Function

Private Function IsBlankText(ByVal s As String) As Boolean
    s = Replace(Replace(Replace(Replace(s, vbCr, ""), Chr$(11), ""), vbTab, ""), ChrW$(160), "")
    IsBlankText = (Len(Trim$(s)) = 0)
End Function

' The box keeps the first part, copies take the others. Each copy goes right
' above the box in the stacking order and its text to where it was.
Private Sub SplitOneBox(ByVal box As Shape, ByVal parts As Collection, ByVal pieces As Collection)
    Dim textAt() As Single
    Dim textLeft() As Single
    Dim listNumber() As Long
    ReDim textAt(1 To parts.Count)
    ReDim textLeft(1 To parts.Count)
    Dim tr As TextRange2
    Set tr = box.TextFrame2.TextRange
    ReDim listNumber(1 To tr.Paragraphs.Count)
    Dim i As Long
    For i = 1 To tr.Paragraphs.Count
        If IsNumbered(tr.Paragraphs(i)) Then listNumber(i) = tr.Paragraphs(i).ParagraphFormat.Bullet.Number
    Next i
    For i = 1 To parts.Count
        textAt(i) = FirstLineBottom(tr.Paragraphs(parts(i)(0)))
        textLeft(i) = tr.Paragraphs(parts(i)(0)).Lines(1).BoundLeft
    Next i
    Call StopShrinkingText(box)

    Dim made As Collection
    Set made = New Collection
    made.Add box
    Dim copyShape As Shape
    For i = 2 To parts.Count
        Set copyShape = box.Duplicate()(1)
        Call PutRightAbove(copyShape, box, i - 1)
        made.Add copyShape
    Next i
    For i = 1 To made.Count
        Call KeepParagraphs(made(i).TextFrame2.TextRange, parts(i)(0), parts(i)(1))
        If parts(i)(0) > 1 Then Call KeepListNumbers(made(i).TextFrame2.TextRange, listNumber, parts(i)(0) - 1)
        ' No inner margin where the box was cut: the parts lie edge to edge and
        ' a filled one does not cover the line above it.
        With made(i).TextFrame2
            If i > 1 Then .MarginTop = 0
            If i < made.Count Then .MarginBottom = 0
            .VerticalAnchor = msoAnchorTop
            .AutoSize = msoAutoSizeShapeToFitText
        End With
        made(i).Left = box.Left
        made(i).Left = made(i).Left + textLeft(i) - made(i).TextFrame2.TextRange.Paragraphs(1).Lines(1).BoundLeft
        made(i).Top = made(i).Top + textAt(i) - FirstLineBottom(made(i).TextFrame2.TextRange.Paragraphs(1))
        pieces.Add made(i)
    Next i
End Sub

' The bottom of the first line: space before a paragraph, which PowerPoint
' leaves out at the top of a box, does not move it.
Private Function FirstLineBottom(ByVal para As TextRange2) As Single
    FirstLineBottom = para.Lines(1).BoundTop + para.Lines(1).BoundHeight
End Function

' Cuts the text down to these paragraphs. The end goes first, together with the
' paragraph mark before it, so no empty paragraph is left.
Private Sub KeepParagraphs(ByVal tr As TextRange2, ByVal firstPara As Long, ByVal lastPara As Long)
    Dim keepFrom As Long
    Dim keepTo As Long
    keepFrom = tr.Paragraphs(firstPara).Start
    keepTo = tr.Paragraphs(lastPara).Start + tr.Paragraphs(lastPara).Length - 1
    If Right$(tr.Paragraphs(lastPara).Text, 1) = vbCr Then keepTo = keepTo - 1
    If keepTo < tr.Length Then tr.Characters(keepTo + 1, tr.Length - keepTo).Delete
    If keepFrom > 1 Then tr.Characters(1, keepFrom - 1).Delete
End Sub

Private Function IsNumbered(ByVal para As TextRange2) As Boolean
    If para.ParagraphFormat.Bullet.Visible Then IsNumbered = (para.ParagraphFormat.Bullet.Type = msoBulletNumbered)
End Function

' A numbered list cut in two goes on with its numbers instead of starting again:
' wherever a number is no longer the one shown before, the list goes on from it.
Private Sub KeepListNumbers(ByVal tr As TextRange2, ByRef listNumber() As Long, ByVal parasBefore As Long)
    Dim i As Long
    For i = 1 To tr.Paragraphs.Count
        If IsNumbered(tr.Paragraphs(i)) Then
            If tr.Paragraphs(i).ParagraphFormat.Bullet.Number <> listNumber(parasBefore + i) Then
                Call StartListAt(tr, i, listNumber(parasBefore + i))
            End If
        End If
    Next i
End Sub

' PowerPoint counts on while level, style and start value stay the same, so the
' rest of the list gets the new start value too.
Private Sub StartListAt(ByVal tr As TextRange2, ByVal firstPara As Long, ByVal firstNumber As Long)
    Dim listLevel As Long
    Dim listStyle As Long
    Dim listStart As Long
    With tr.Paragraphs(firstPara).ParagraphFormat
        listLevel = .IndentLevel
        listStyle = .Bullet.Style
        listStart = .Bullet.StartValue
    End With
    Dim i As Long
    For i = firstPara To tr.Paragraphs.Count
        With tr.Paragraphs(i).ParagraphFormat
            If .IndentLevel < listLevel Then Exit Sub
            If .IndentLevel = listLevel Then
                If Not IsNumbered(tr.Paragraphs(i)) Then Exit Sub
                ' Another style or start value is a new list with numbers of its own.
                If .Bullet.Style <> listStyle Or .Bullet.StartValue <> listStart Then Exit Sub
                .Bullet.StartValue = firstNumber
            End If
        End With
    Next i
End Sub

Private Sub PutRightAbove(ByVal shp As Shape, ByVal box As Shape, ByVal steps As Long)
    Dim guard As Long
    guard = shp.Parent.Shapes.Count
    Do While shp.ZOrderPosition > box.ZOrderPosition + steps And guard > 0
        shp.ZOrder msoSendBackward
        guard = guard - 1
    Loop
End Sub

' =====================================================================
' Shared
' =====================================================================
' The selected text boxes (or the one the cursor is in). problem is set when
' something else is selected as well.
Private Function SelectedTextBoxes(ByRef problem As String) As Collection
    Dim found As Collection
    Set found = New Collection
    Set SelectedTextBoxes = found
    If Presentations.Count = 0 Then Exit Function

    Dim sel As Selection
    On Error Resume Next
    Set sel = ActiveWindow.Selection
    On Error GoTo 0
    If sel Is Nothing Then Exit Function
    If sel.Type <> ppSelectionShapes And sel.Type <> ppSelectionText Then Exit Function

    Dim picked As ShapeRange
    Set picked = PL_SelectedShapes(sel)
    If picked Is Nothing Then Exit Function
    Dim shp As Shape
    For Each shp In picked
        If IsPlainTextBox(shp) Then
            found.Add shp
        Else
            problem = cONLY_TEXT_BOXES
        End If
    Next shp
End Function

Private Function IsPlainTextBox(ByVal shp As Shape) As Boolean
    If shp.Type <> msoTextBox Then Exit Function
    If shp.Child Then Exit Function
    If StrComp(Left$(shp.Name, 3), "PL_", vbTextCompare) = 0 Then Exit Function
    If shp.Tags("PL_BADGE") <> "" Or shp.Tags("PL_NOTES") <> "" Or shp.Tags("PL_HIGHLIGHT") <> "" Then Exit Function
    IsPlainTextBox = True
End Function

Private Function HasEquation(ByVal shp As Shape) As Boolean
    On Error Resume Next
    HasEquation = (shp.TextFrame2.TextRange.MathZones.Count > 0)
End Function

' An animation of the box, an animation started by clicking it, or an action on
' the box itself.
Private Function HasEffectOrAction(ByVal shp As Shape) As Boolean
    On Error GoTo SafeExit
    If shp.ActionSettings(ppMouseClick).Action <> ppActionNone Or shp.ActionSettings(ppMouseOver).Action <> ppActionNone Then
        HasEffectOrAction = True
        Exit Function
    End If
    Dim sld As Object
    Set sld = shp.Parent
    Dim eff As Effect
    For Each eff In sld.TimeLine.MainSequence
        If eff.Shape.Id = shp.Id Then HasEffectOrAction = True
    Next eff
    Dim i As Long
    For i = 1 To sld.TimeLine.InteractiveSequences.Count
        For Each eff In sld.TimeLine.InteractiveSequences(i)
            If eff.Shape.Id = shp.Id Then HasEffectOrAction = True
            If eff.Timing.TriggerShape.Id = shp.Id Then HasEffectOrAction = True
        Next eff
    Next i
SafeExit:
End Function

' Text that PowerPoint shrinks to fit its box reads as the size it is shown at,
' but a size written to it is shrunk again (measured: 12 pt became 11). So such
' a box gets the sizes it is shown at and grows with its text instead. The lines
' are also shown up to 0.2 line closer, which PowerPoint does not report: the
' step that gives the height seen before is the right one.
Private Sub StopShrinkingText(ByVal shp As Shape)
    If shp.TextFrame2.AutoSize <> msoAutoSizeTextToFitShape Then Exit Sub
    If Not shp.TextFrame2.HasText Then Exit Sub
    Dim tr As TextRange2
    Set tr = shp.TextFrame2.TextRange
    Dim shown As Collection
    Set shown = New Collection
    Dim shownHeight As Single
    shownHeight = tr.BoundHeight
    Dim i As Long
    For i = 1 To tr.Runs.Count
        shown.Add Array(tr.Runs(i).Start, tr.Runs(i).Length, tr.Runs(i).Font.Size)
    Next i
    shp.TextFrame2.AutoSize = msoAutoSizeNone
    For i = 1 To shown.Count
        tr.Characters(shown(i)(0), shown(i)(1)).Font.Size = shown(i)(2)
    Next i

    Dim spacing() As Single
    ReDim spacing(1 To tr.Paragraphs.Count)
    For i = 1 To tr.Paragraphs.Count
        spacing(i) = tr.Paragraphs(i).ParagraphFormat.SpaceWithin
    Next i
    Dim tenths As Long
    Dim bestTenths As Long
    Dim smallestGap As Single
    smallestGap = Abs(tr.BoundHeight - shownHeight)
    For tenths = 1 To 2
        Call SetLinesCloser(tr, spacing, tenths / 10!)
        If Abs(tr.BoundHeight - shownHeight) < smallestGap Then
            smallestGap = Abs(tr.BoundHeight - shownHeight)
            bestTenths = tenths
        End If
    Next tenths
    Call SetLinesCloser(tr, spacing, bestTenths / 10!)
    shp.TextFrame2.AutoSize = msoAutoSizeShapeToFitText
End Sub

Private Sub SetLinesCloser(ByVal tr As TextRange2, ByRef spacing() As Single, ByVal lessLines As Single)
    Dim i As Long
    For i = 1 To UBound(spacing)
        With tr.Paragraphs(i).ParagraphFormat
            If .LineRuleWithin And spacing(i) - lessLines > 0.1! Then .SpaceWithin = spacing(i) - lessLines
        End With
    Next i
End Sub

' A box of fixed height gets as high as its text needs; it never gets lower.
Private Sub GrowToText(ByVal shp As Shape)
    If shp.TextFrame2.AutoSize <> msoAutoSizeNone Then Exit Sub
    Dim needed As Single
    needed = shp.TextFrame2.TextRange.BoundHeight + shp.TextFrame2.MarginTop + shp.TextFrame2.MarginBottom
    If needed > shp.Height Then shp.Height = needed
End Sub

' A slide not shown in the window cannot select; that is no reason to fail.
Private Sub SelectShape(ByVal shp As Shape, ByVal alone As Boolean)
    On Error Resume Next
    shp.Select IIf(alone, msoTrue, msoFalse)
End Sub
