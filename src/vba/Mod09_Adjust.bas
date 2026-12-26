Attribute VB_Name = "Mod09_Adjust"
Option Explicit

' =====================================================================
' PL Tools tab > Adjust: Line - / +
' =====================================================================
' One small step per click on the lines of the current selection. The align and
' distribute buttons beside them are PowerPoint's own commands (idMso in
' ribbonManu.xml) and have no code here.
'
' Every spacing is read before the first one is written, and the new values are
' written as absolute numbers. So differences are kept, a merged table cell
' reached at several places changes once, and nothing changes at all when one
' value is already at its smallest.

Private Const cLINE_STEP_LINES As Single = 0.1!
Private Const cLINE_STEP_PT As Single = 1!
Private Const cMIN_LINES As Single = 0.5!
Private Const cMIN_LINE_PT As Single = 1!
Private Const cMAX_DEPTH As Long = 20
Private Const cTITLE As String = "Adjust Text"
Private Const cSELECT_MSG As String = "Select a shape, text box or table with text first."

' direction: 1 further apart, -1 closer. Spacing set in lines moves by 0.1 line,
' spacing set in points by 1 pt; each paragraph keeps its own kind.
Public Sub ChangeLineSpacing(ByVal direction As Long)
    Const cRoutine As String = "ChangeLineSpacing"
    On Error GoTo ErrHandler

    Dim parts As Collection
    Set parts = SelectedTextParts()
    If parts.Count = 0 Then
        PL_MsgBox cSELECT_MSG, vbExclamation, cTITLE
        Exit Sub
    End If

    ' 1. Read: one entry per paragraph (part, paragraph number, spacing);
    ' number 0 is a whole empty table cell.
    Dim steps As Collection
    Set steps = New Collection
    Dim part As Object
    Dim i As Long
    Dim newSpacing As Single
    Dim tooClose As Boolean
    For Each part In parts
        If part.Length = 0 Then
            newSpacing = SteppedSpacing(part.ParagraphFormat, direction, tooClose)
            steps.Add Array(part, 0, newSpacing)
        Else
            For i = 1 To part.Paragraphs.Count
                newSpacing = SteppedSpacing(part.Paragraphs(i).ParagraphFormat, direction, tooClose)
                steps.Add Array(part, i, newSpacing)
            Next i
        End If
    Next part
    If direction < 0 And tooClose Then
        PL_MsgBox "Some of the lines are already as close as they go. Nothing was changed.", vbInformation, cTITLE
        Exit Sub
    End If

    ' 2. Write.
    Dim changing As Boolean
    changing = True
    PL_BeginUndoEntry
    PL_FreezeRedraw True
    Dim lineStep As Variant
    For Each lineStep In steps
        If lineStep(1) = 0 Then
            lineStep(0).ParagraphFormat.SpaceWithin = lineStep(2)
        Else
            lineStep(0).Paragraphs(lineStep(1)).ParagraphFormat.SpaceWithin = lineStep(2)
        End If
    Next lineStep
    PL_FreezeRedraw False
    PL_ReportResult "Spacing changed"
    Exit Sub

ErrHandler:
    Dim errText As String
    errText = "Error #" & Err.Number & vbCrLf & Err.Description
    If changing Then errText = errText & vbCrLf & vbCrLf & "Use Undo (Ctrl+Z) to take back what was changed."
    PL_FreezeRedraw False
    PL_MsgBox errText, vbCritical, cRoutine
End Sub

' Rounded, so many small steps do not drift (0.9 + 0.1 + 0.1 is 1.1).
Private Function SteppedValue(ByVal current As Single, ByVal change As Single) As Single
    SteppedValue = CSng(Round(CDbl(current) + CDbl(change), 2))
End Function

Private Function SteppedSpacing(ByVal paraFormat As Object, ByVal direction As Long, ByRef tooClose As Boolean) As Single
    If paraFormat.LineRuleWithin = msoFalse Then
        SteppedSpacing = SteppedValue(paraFormat.SpaceWithin, direction * cLINE_STEP_PT)
        If SteppedSpacing < cMIN_LINE_PT Then tooClose = True
    Else
        SteppedSpacing = SteppedValue(paraFormat.SpaceWithin, direction * cLINE_STEP_LINES)
        If SteppedSpacing < cMIN_LINES Then tooClose = True
    End If
End Function

' The selected text as TextRange2 objects:
' - shapes selected: all their text; tables, groups and SmartArt inside too.
'   One shape clicked inside a group: only that shape.
' - several table cells selected: those cells.
' - characters selected: only those.
' - just the cursor in a text box or table: the whole text box or table.
Private Function SelectedTextParts() As Collection
    Dim parts As Collection
    Set parts = New Collection
    Set SelectedTextParts = parts
    If Presentations.Count = 0 Then Exit Function

    Dim sel As Selection
    On Error Resume Next
    Set sel = ActiveWindow.Selection
    On Error GoTo 0
    If sel Is Nothing Then Exit Function

    If sel.Type = ppSelectionText Then
        If sel.TextRange2.Length > 0 Then
            parts.Add sel.TextRange2
            Exit Function
        End If
    ElseIf sel.Type <> ppSelectionShapes Then
        Exit Function
    End If

    Dim picked As ShapeRange
    Set picked = PL_SelectedShapes(sel)
    If picked Is Nothing Then Exit Function
    Dim shp As Shape
    For Each shp In picked
        Call AddShapeText(shp, parts, 0, sel.Type = ppSelectionShapes)
    Next shp
End Function

' Empty table cells are included (their text may come later); other
' shapes only when they have text. useCellSelection: of a table take only the
' selected cells, when some are (PL_HasSelectedCells).
Private Sub AddShapeText(ByVal shp As Shape, ByVal parts As Collection, ByVal depth As Long, ByVal useCellSelection As Boolean)
    If depth > cMAX_DEPTH Then Exit Sub
    Dim cellsOnly As Boolean
    Dim r As Long
    Dim c As Long
    If shp.Type = msoGroup Then
        Dim subShp As Shape
        For Each subShp In shp.GroupItems
            Call AddShapeText(subShp, parts, depth + 1, False)
        Next subShp
    ElseIf shp.HasTable Then
        If useCellSelection Then cellsOnly = PL_HasSelectedCells(shp.Table)
        For r = 1 To shp.Table.Rows.Count
            For c = 1 To shp.Table.Columns.Count
                If Not cellsOnly Then
                    parts.Add shp.Table.Cell(r, c).Shape.TextFrame2.TextRange
                ElseIf shp.Table.Cell(r, c).Selected Then
                    parts.Add shp.Table.Cell(r, c).Shape.TextFrame2.TextRange
                End If
            Next c
        Next r
    ElseIf shp.HasSmartArt Then
        Dim node As Object
        For Each node In shp.SmartArt.AllNodes
            If node.TextFrame2.HasText Then parts.Add node.TextFrame2.TextRange
        Next node
    ElseIf shp.HasTextFrame Then
        If shp.TextFrame2.HasText Then parts.Add shp.TextFrame2.TextRange
    End If
End Sub
