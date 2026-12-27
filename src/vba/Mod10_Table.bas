Attribute VB_Name = "Mod10_Table"
Option Explicit

' =====================================================================
' PL Tools tab > Table: Table Lines
' =====================================================================
' One click gives the selected table the report look: a line above and below
' the header rows and one under the last row, header text bold, no other lines
' and no cell fills. Line color and weight come from Table Settings.
' Kept: text, its fonts, italics, size, color and alignment, column widths,
' merged cells.
'
' PowerPoint's own table style "No Style, No Grid" is applied without keeping
' the old formatting: that clears style lines, hand-made lines and fills at once
' (hiding single borders one by one does not hide those of a table style).
' It also resets the font names and italics of all text, with SaveFormatting True
' as well as False (measured in the saved file; size, bold, underline, color and
' spacing stay), so those are noted before and put back after (since 1.7.1).
' Rows that grew meanwhile (a wider font) shrink back by themselves.

Private Const cTITLE As String = "Table Lines"
Private Const cSTYLE_NO_GRID As String = "{2D5ABB26-0587-4C30-8999-92F81FD0307C}"
' Text below this contrast (1 to 21) to the slide behind it counts as unreadable.
Private Const cMIN_CONTRAST As Double = 1.5

Public Sub FormatTableLines()
    Const cRoutine As String = "FormatTableLines"
    On Error GoTo ErrHandler

    Dim tableShapes As Collection
    Set tableShapes = SelectedTableShapes()
    If tableShapes.Count = 0 Then
        PL_MsgBox "Select a table first.", vbExclamation, cTITLE
        Exit Sub
    End If

    ' Read before the first change: which rows are the header.
    Dim useCells As Boolean
    useCells = (ActiveWindow.Selection.Type = ppSelectionShapes)
    Dim headerRows As Collection
    Set headerRows = New Collection
    Dim shp As Shape
    For Each shp In tableShapes
        headerRows.Add HeaderRowCount(shp.Table, shp.Top, useCells)
    Next shp

    Dim changing As Boolean
    changing = True
    PL_BeginUndoEntry
    PL_FreezeRedraw True
    Dim i As Long
    For i = 1 To tableShapes.Count
        Call FormatOneTable(tableShapes(i), headerRows(i), Settings_HexToRGB(Settings_GetTableLineColor()), _
                            Settings_GetTableLineWeight())
    Next i
    PL_FreezeRedraw False
    PL_ReportResult "Table lines set"
    Exit Sub

ErrHandler:
    Dim errText As String
    errText = "Error #" & Err.Number & vbCrLf & Err.Description
    If changing Then errText = errText & vbCrLf & vbCrLf & "Use Undo (Ctrl+Z) to take back what was changed."
    PL_FreezeRedraw False
    PL_MsgBox errText, vbCritical, cRoutine
End Sub

' The selected tables; with the cursor or selected text in a table, that table.
Private Function SelectedTableShapes() As Collection
    Dim found As Collection
    Set found = New Collection
    Set SelectedTableShapes = found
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
        If shp.HasTable Then found.Add shp
    Next shp
End Function

' How many rows from the top are the header:
' - the first row; with cells selected from the first row down to a row above
'   the last one, the rows down to there
' - and as far down as a header cell merged with cells below it reaches. A cell
'   merged down to the last row (a label along the whole table) does not count.
Private Function HeaderRowCount(ByVal tbl As Table, ByVal tableTop As Single, ByVal useCells As Boolean) As Long
    Dim lastRow As Long
    lastRow = tbl.Rows.Count
    HeaderRowCount = 1
    If lastRow = 1 Then Exit Function

    Dim r As Long
    Dim c As Long
    Dim topRowSelected As Boolean
    Dim lastSelected As Long
    If useCells Then
        For r = 1 To lastRow
            For c = 1 To tbl.Columns.Count
                If tbl.Cell(r, c).Selected Then
                    If r = 1 Then topRowSelected = True
                    lastSelected = r
                End If
            Next c
        Next r
        If topRowSelected And lastSelected < lastRow Then HeaderRowCount = lastSelected
    End If

    Dim rowBottom() As Single
    ReDim rowBottom(0 To lastRow)
    rowBottom(0) = tableTop
    For r = 1 To lastRow
        rowBottom(r) = rowBottom(r - 1) + tbl.Rows(r).Height
    Next r
    Dim cellEnd As Long
    r = 1
    Do While r <= HeaderRowCount
        For c = 1 To tbl.Columns.Count
            cellEnd = RowAtBottom(rowBottom, tbl.Cell(r, c).Shape)
            If cellEnd > HeaderRowCount And cellEnd < lastRow Then HeaderRowCount = cellEnd
        Next c
        r = r + 1
    Loop
End Function

' The row a cell ends in: a merged cell reports the place of the whole merged area.
Private Function RowAtBottom(ByRef rowBottom() As Single, ByVal cellShape As Shape) As Long
    Dim r As Long
    For r = 1 To UBound(rowBottom)
        If rowBottom(r) >= cellShape.Top + cellShape.Height - 0.5! Then Exit For
    Next r
    If r > UBound(rowBottom) Then r = UBound(rowBottom)
    RowAtBottom = r
End Function

Private Sub FormatOneTable(ByVal shp As Shape, ByVal headerRows As Long, ByVal lineRGB As Long, ByVal lineWeight As Single)
    Dim tbl As Table
    Set tbl = shp.Table
    Dim lastRow As Long
    Dim lastCol As Long
    lastRow = tbl.Rows.Count
    lastCol = tbl.Columns.Count

    Dim r As Long
    Dim c As Long
    Dim behind As Collection
    Set behind = FilledShapesBehind(shp)
    ' The text that can be read now: what has to stay so.
    Dim readable() As Collection
    ReDim readable(1 To lastRow, 1 To lastCol)
    Dim fonts() As Collection
    ReDim fonts(1 To lastRow, 1 To lastCol)
    For r = 1 To lastRow
        For c = 1 To lastCol
            Set fonts(r, c) = FontParts(tbl.Cell(r, c).Shape.TextFrame.TextRange)
            Set readable(r, c) = ReadableParts(tbl.Cell(r, c).Shape, ColorBehind(tbl.Cell(r, c).Shape, shp, behind))
        Next c
    Next r

    tbl.ApplyStyle cSTYLE_NO_GRID, False

    For r = 1 To lastRow
        For c = 1 To lastCol
            Call RestoreFonts(tbl.Cell(r, c).Shape.TextFrame.TextRange, fonts(r, c))
            If r <= headerRows Then tbl.Cell(r, c).Shape.TextFrame.TextRange.Font.Bold = msoTrue
        Next c
    Next r
    ' Only now: until all fonts are back, rows can be taller and text elsewhere.
    For r = 1 To lastRow
        For c = 1 To lastCol
            ' White header text on a dark fill would vanish with the fill.
            Call KeepTextReadable(tbl.Cell(r, c).Shape.TextFrame.TextRange, readable(r, c), ColorBehind(tbl.Cell(r, c).Shape, shp, behind))
        Next c
    Next r
    For c = 1 To lastCol
        Call SetCellLine(tbl.Cell(1, c), ppBorderTop, lineRGB, lineWeight)
        Call SetCellLine(tbl.Cell(headerRows, c), ppBorderBottom, lineRGB, lineWeight)
        Call SetCellLine(tbl.Cell(lastRow, c), ppBorderBottom, lineRGB, lineWeight)
    Next c
End Sub

Private Sub SetCellLine(ByVal tblCell As Cell, ByVal side As PpBorderType, ByVal lineRGB As Long, ByVal lineWeight As Single)
    With tblCell.Borders(side)
        .Visible = msoTrue
        .ForeColor.RGB = lineRGB
        .Weight = lineWeight
        .DashStyle = msoLineSolid
        .Transparency = 0
    End With
End Sub

' The fonts of a cell's text, run by run: Array(start, length, Latin, East Asian,
' complex script, italic). An empty cell has no runs; it keeps its font by itself.
Private Function FontParts(ByVal tr As TextRange) As Collection
    Dim parts As Collection
    Set parts = New Collection
    Set FontParts = parts
    Dim runPart As TextRange
    For Each runPart In tr.Runs
        With runPart.Font
            parts.Add Array(runPart.Start, runPart.Length, .Name, .NameFarEast, .NameComplexScript, .Italic)
        End With
    Next runPart
End Function

' By position, like KeepTextReadable. Only what changed is written: text in the
' theme's body font stays tied to the theme. A Latin theme font reads as its plain
' name, so two cases look the same but change their tie to the theme: the heading
' font comes back by name, and the body font chosen by name follows the theme.
Private Sub RestoreFonts(ByVal tr As TextRange, ByVal parts As Collection)
    Dim part As Variant
    For Each part In parts
        With tr.Characters(part(0), part(1)).Font
            If .Name <> part(2) Then .Name = part(2)
            If .NameFarEast <> part(3) Then .NameFarEast = part(3)
            If .NameComplexScript <> part(4) Then .NameComplexScript = part(4)
            If .Italic <> part(5) Then .Italic = part(5)
        End With
    Next part
End Sub

' The runs of a cell that stand out from what is behind them: Array(start, length).
' Text hidden on purpose (white on white) is not among them. On a gradient or a
' picture all text counts as readable.
Private Function ReadableParts(ByVal cellShape As Shape, ByVal backgroundRGB As Long) As Collection
    Dim parts As Collection
    Set parts = New Collection
    Set ReadableParts = parts
    Dim plainFill As Boolean
    Dim cellRGB As Long
    plainFill = True
    cellRGB = backgroundRGB
    If cellShape.Fill.Visible Then
        plainFill = (cellShape.Fill.Type = msoFillSolid)
        If plainFill Then cellRGB = BlendColors(cellShape.Fill.ForeColor.RGB, backgroundRGB, cellShape.Fill.Transparency)
    End If
    Dim runPart As TextRange
    For Each runPart In cellShape.TextFrame.TextRange.Runs
        If Not plainFill Then
            parts.Add Array(runPart.Start, runPart.Length)
        ElseIf ColorContrast(runPart.Font.Color.RGB, cellRGB) >= cMIN_CONTRAST Then
            parts.Add Array(runPart.Start, runPart.Length)
        End If
    Next runPart
End Function

' Text that can no longer be told from what is behind it takes the theme's text
' color, or black or white when that one is no better (a dark slide made with a
' light theme). Every other color (red numbers) stays. By position, not by run:
' runs join when their colors become equal.
Private Sub KeepTextReadable(ByVal tr As TextRange, ByVal parts As Collection, ByVal backgroundRGB As Long)
    Dim part As Variant
    For Each part In parts
        With tr.Characters(part(0), part(1)).Font.Color
            If ColorContrast(.RGB, backgroundRGB) < cMIN_CONTRAST Then
                .ObjectThemeColor = msoThemeColorText1
                If ColorContrast(.RGB, backgroundRGB) < cMIN_CONTRAST Then
                    .RGB = IIf(RelativeLuminance(backgroundRGB) < 0.18, RGB(255, 255, 255), RGB(0, 0, 0))
                End If
            End If
        End With
    Next part
End Sub

' Shapes with a plain fill below the table in the stacking order, lowest first
' (a colored card the table lies on).
Private Function FilledShapesBehind(ByVal shp As Shape) As Collection
    Dim found As Collection
    Set found = New Collection
    Set FilledShapesBehind = found
    On Error GoTo SafeExit
    Dim slideShapes As Object
    Set slideShapes = shp.Parent.Shapes
    Dim i As Long
    Dim k As Long
    For i = 1 To slideShapes.Count
        If slideShapes(i).ZOrderPosition < shp.ZOrderPosition Then
            If Not CBool(slideShapes(i).Visible) Then
                ' Hidden, a group with all its parts.
            ElseIf slideShapes(i).Type = msoGroup Then
                For k = 1 To slideShapes(i).GroupItems.Count
                    If IsFilledShape(slideShapes(i).GroupItems(k)) Then found.Add slideShapes(i).GroupItems(k)
                Next k
            ElseIf IsFilledShape(slideShapes(i)) Then
                found.Add slideShapes(i)
            End If
        End If
    Next i
SafeExit:
End Function

' Step by step: reading the transparency of a shape without fill may fail.
Private Function IsFilledShape(ByVal shp As Shape) As Boolean
    On Error GoTo SafeExit
    Select Case shp.Type
        Case msoAutoShape, msoTextBox, msoPlaceholder, msoFreeform
        Case Else
            Exit Function
    End Select
    If Not CBool(shp.Visible) Then Exit Function
    If Not CBool(shp.Fill.Visible) Then Exit Function
    If shp.Fill.Type = msoFillSolid Then
        IsFilledShape = (shp.Fill.Transparency < 1)
    Else
        IsFilledShape = (shp.Fill.Type = msoFillGradient)
    End If
SafeExit:
End Function

' The color behind the middle of a cell's text, its own fill left out: the slide
' and the shapes there, one over the other; white for a picture or unknown.
' The place of cell text is measured from the corner of the table.
Private Function ColorBehind(ByVal cellShape As Shape, ByVal tableShape As Shape, ByVal behind As Collection) As Long
    ColorBehind = RGB(255, 255, 255)
    On Error GoTo SafeExit
    Dim midX As Single
    Dim midY As Single
    With cellShape.TextFrame.TextRange
        midX = tableShape.Left + .BoundLeft + .BoundWidth / 2!
        midY = tableShape.Top + .BoundTop + .BoundHeight / 2!
    End With
    With tableShape.Parent.Background.Fill
        If .Type = msoFillSolid Or .Type = msoFillGradient Then ColorBehind = .ForeColor.RGB
    End With
    Dim shp As Shape
    For Each shp In behind
        If shp.Left <= midX And shp.Left + shp.Width >= midX And shp.Top <= midY And shp.Top + shp.Height >= midY Then
            If shp.Fill.Type = msoFillSolid Then
                ColorBehind = BlendColors(shp.Fill.ForeColor.RGB, ColorBehind, shp.Fill.Transparency)
            Else
                ColorBehind = shp.Fill.ForeColor.RGB
            End If
        End If
    Next shp
SafeExit:
End Function

' A color seen through: transparency 0 gives the top color, 1 the one behind it.
Private Function BlendColors(ByVal topRGB As Long, ByVal backRGB As Long, ByVal transparency As Single) As Long
    BlendColors = RGB((topRGB And &HFF&) * (1! - transparency) + (backRGB And &HFF&) * transparency, _
                      ((topRGB \ &H100&) And &HFF&) * (1! - transparency) + ((backRGB \ &H100&) And &HFF&) * transparency, _
                      ((topRGB \ &H10000) And &HFF&) * (1! - transparency) + ((backRGB \ &H10000) And &HFF&) * transparency)
End Function

' Contrast ratio of two colors (WCAG): 1 the same, 21 black on white.
Private Function ColorContrast(ByVal colorA As Long, ByVal colorB As Long) As Double
    Dim lumA As Double
    Dim lumB As Double
    lumA = RelativeLuminance(colorA) + 0.05
    lumB = RelativeLuminance(colorB) + 0.05
    If lumA > lumB Then
        ColorContrast = lumA / lumB
    Else
        ColorContrast = lumB / lumA
    End If
End Function

Private Function RelativeLuminance(ByVal rgbColor As Long) As Double
    RelativeLuminance = 0.2126 * LinearChannel(rgbColor And &HFF&) + _
                        0.7152 * LinearChannel((rgbColor \ &H100&) And &HFF&) + _
                        0.0722 * LinearChannel((rgbColor \ &H10000) And &HFF&)
End Function

Private Function LinearChannel(ByVal channel As Long) As Double
    Dim v As Double
    v = channel / 255#
    If v <= 0.03928 Then
        LinearChannel = v / 12.92
    Else
        LinearChannel = ((v + 0.055) / 1.055) ^ 2.4
    End If
End Function
