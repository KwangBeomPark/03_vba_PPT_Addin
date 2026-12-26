Attribute VB_Name = "Mod03_ImgSave"
Option Explicit

' Copy Slide as PNG: uses the PL Tools tab Settings > Slide Width (default 1000 px),
' the same width as Send to me and Export Images, plus the Settings outline and
' PNG/JPG options. There is no separate clipboard width setting.
Private Const cCF_BITMAP As Long = 2
Private Const cGMEM_MOVEABLE As Long = &H2
Private Const cIMAGE_BITMAP As Long = 0
Private Const cCLIPBOARD_OPEN_ATTEMPTS As Long = 10

#If VBA7 Then
Private Type GdiplusStartupInput
    GdiplusVersion As Long
    DebugEventCallback As LongPtr
    SuppressBackgroundThread As Long
    SuppressExternalCodecs As Long
End Type
Private Declare PtrSafe Function GdiplusStartup Lib "gdiplus" (ByRef token As LongPtr, ByRef inputBuf As GdiplusStartupInput, ByVal outputBuf As LongPtr) As Long
Private Declare PtrSafe Sub GdiplusShutdown Lib "gdiplus" (ByVal token As LongPtr)
Private Declare PtrSafe Function GdipCreateBitmapFromFile Lib "gdiplus" (ByVal fileName As LongPtr, ByRef bitmap As LongPtr) As Long
Private Declare PtrSafe Function GdipCreateHBITMAPFromBitmap Lib "gdiplus" (ByVal bitmap As LongPtr, ByRef hbmReturn As LongPtr, ByVal background As Long) As Long
Private Declare PtrSafe Function GdipDisposeImage Lib "gdiplus" (ByVal image As LongPtr) As Long
Private Declare PtrSafe Function CopyImage Lib "user32" (ByVal handle As LongPtr, ByVal imageType As Long, ByVal cx As Long, ByVal cy As Long, ByVal flags As Long) As LongPtr
Private Declare PtrSafe Function DeleteObject Lib "gdi32" (ByVal hObject As LongPtr) As Long
Private Declare PtrSafe Function OpenClipboard Lib "user32" (ByVal hWndNewOwner As LongPtr) As Long
Private Declare PtrSafe Function EmptyClipboard Lib "user32" () As Long
Private Declare PtrSafe Function CloseClipboard Lib "user32" () As Long
Private Declare PtrSafe Function SetClipboardData Lib "user32" (ByVal uFormat As Long, ByVal hMem As LongPtr) As LongPtr
Private Declare PtrSafe Function RegisterClipboardFormatW Lib "user32" (ByVal lpszFormat As LongPtr) As Long
Private Declare PtrSafe Function GlobalAlloc Lib "kernel32" (ByVal uFlags As Long, ByVal dwBytes As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalLock Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
Private Declare PtrSafe Function GlobalUnlock Lib "kernel32" (ByVal hMem As LongPtr) As Long
Private Declare PtrSafe Function GlobalFree Lib "kernel32" (ByVal hMem As LongPtr) As LongPtr
Private Declare PtrSafe Sub RtlMoveMemory Lib "kernel32" (ByVal destination As LongPtr, ByRef source As Any, ByVal length As LongPtr)
Private Declare PtrSafe Sub Sleep Lib "kernel32" (ByVal milliseconds As Long)
#Else
Private Type GdiplusStartupInput
    GdiplusVersion As Long
    DebugEventCallback As Long
    SuppressBackgroundThread As Long
    SuppressExternalCodecs As Long
End Type
Private Declare Function GdiplusStartup Lib "gdiplus" (ByRef token As Long, ByRef inputBuf As GdiplusStartupInput, ByVal outputBuf As Long) As Long
Private Declare Sub GdiplusShutdown Lib "gdiplus" (ByVal token As Long)
Private Declare Function GdipCreateBitmapFromFile Lib "gdiplus" (ByVal fileName As Long, ByRef bitmap As Long) As Long
Private Declare Function GdipCreateHBITMAPFromBitmap Lib "gdiplus" (ByVal bitmap As Long, ByRef hbmReturn As Long, ByVal background As Long) As Long
Private Declare Function GdipDisposeImage Lib "gdiplus" (ByVal image As Long) As Long
Private Declare Function CopyImage Lib "user32" (ByVal handle As Long, ByVal imageType As Long, ByVal cx As Long, ByVal cy As Long, ByVal flags As Long) As Long
Private Declare Function DeleteObject Lib "gdi32" (ByVal hObject As Long) As Long
Private Declare Function OpenClipboard Lib "user32" (ByVal hWndNewOwner As Long) As Long
Private Declare Function EmptyClipboard Lib "user32" () As Long
Private Declare Function CloseClipboard Lib "user32" () As Long
Private Declare Function SetClipboardData Lib "user32" (ByVal uFormat As Long, ByVal hMem As Long) As Long
Private Declare Function RegisterClipboardFormatW Lib "user32" (ByVal lpszFormat As Long) As Long
Private Declare Function GlobalAlloc Lib "kernel32" (ByVal uFlags As Long, ByVal dwBytes As Long) As Long
Private Declare Function GlobalLock Lib "kernel32" (ByVal hMem As Long) As Long
Private Declare Function GlobalUnlock Lib "kernel32" (ByVal hMem As Long) As Long
Private Declare Function GlobalFree Lib "kernel32" (ByVal hMem As Long) As Long
Private Declare Sub RtlMoveMemory Lib "kernel32" (ByVal destination As Long, ByRef source As Any, ByVal length As Long)
Private Declare Sub Sleep Lib "kernel32" (ByVal milliseconds As Long)
#End If

Sub ExportVisibleSlidesAsImages()
    Const cRoutine As String = "ExportVisibleSlidesAsImages"
    On Error GoTo ErrHandler

    If Presentations.Count = 0 Then
        MsgBox "No presentation is currently open.", vbExclamation, "Error"
        Exit Sub
    End If

    Dim pres As Presentation
    Set pres = ActivePresentation

    Dim exportRootPath As String
    Dim runFolderPath As String
    Dim sld As Slide
    Dim exportWidth As Long
    Dim exportHeight As Long
    Dim i As Long
    Dim exportedCount As Long
    Dim totalToExport As Long
    Dim fileNameOnly As String
    Dim exportFilePath As String

    Dim objFSO As Object
    Set objFSO = CreateObject("Scripting.FileSystemObject")

    ' A range that matches no slide stops here, before any folder is created
    ' (an empty result used to fall through to "All").
    If PL_ExpandSlideNumbers(g_sSlideNumbers, pres.Slides.Count) = "" Then
        PL_MsgBox "No valid slides match the specified range ('" & g_sSlideNumbers & "').", vbExclamation, "Export Images"
        GoTo CleanExit
    End If

    ' Always <Documents>\PPT_ImageExport; the folder opens when the export ends.
    ' Windows reports the real Documents folder (it may be moved to OneDrive).
    exportRootPath = ""
    On Error Resume Next
    exportRootPath = CreateObject("WScript.Shell").SpecialFolders("MyDocuments")
    On Error GoTo ErrHandler
    If exportRootPath = "" Then exportRootPath = Environ("USERPROFILE") & "\Documents"
    exportRootPath = exportRootPath & "\PPT_ImageExport"
    
    If Not objFSO.FolderExists(exportRootPath) Then objFSO.CreateFolder exportRootPath

    ' Keep every export in a new folder. This avoids overwriting or deleting
    ' images created by a different presentation or an earlier run.
    fileNameOnly = GetSafePresentationBaseName(pres)
    runFolderPath = CreateUniqueExportFolder(objFSO, exportRootPath, fileNameOnly)
    If runFolderPath = "" Then
        Err.Raise vbObjectError + 710, cRoutine, "Could not create an export folder."
    End If

    ' Export resolution (preserve the slide aspect ratio instead of forcing 16:9)
    ' Use ribbon width if configured, otherwise default to 1280
    If g_lWidth > 0 Then
        exportWidth = g_lWidth
    Else
        exportWidth = 1280
    End If
    exportHeight = CLng(exportWidth * (pres.PageSetup.SlideHeight / pres.PageSetup.SlideWidth))

    ' Determine which slides to export (honor g_sSlideNumbers from ribbon)
    Dim resolvedSlides As String
    resolvedSlides = PL_ExpandSlideNumbers(g_sSlideNumbers, pres.Slides.Count)

    Dim selectedIndices As Object
    Set selectedIndices = CreateObject("Scripting.Dictionary")

    If resolvedSlides = "All" Then
        For i = 1 To pres.Slides.Count
            selectedIndices(CStr(i)) = True
        Next i
    Else
        Dim parts() As String, pIdx As Long
        parts = Split(resolvedSlides, ",")
        For pIdx = LBound(parts) To UBound(parts)
            If Trim$(parts(pIdx)) <> "" Then selectedIndices(Trim$(parts(pIdx))) = True
        Next pIdx
    End If

    If selectedIndices.Count = 0 Then
        MsgBox "No valid slides match the specified range ('" & g_sSlideNumbers & "').", vbExclamation, "Export Images"
        GoTo CleanExit
    End If

    ' Export slides as PNG images
    Call PL_ResetCancelState
    PL_SetScreenUpdating False
    totalToExport = selectedIndices.Count
    Dim bCanceled As Boolean

    For Each sld In pres.Slides
        DoEvents
        If PL_IsCancelRequested() Then
            bCanceled = True
            Exit For
        End If
        i = sld.SlideIndex
        If selectedIndices.Exists(CStr(i)) Then
            If sld.SlideShowTransition.Hidden = msoFalse Then
                PL_UpdateStatusBar "PL Tools: Exporting slide " & CStr(i) & "..."
                exportFilePath = runFolderPath & "\" & fileNameOnly & "_Slide_" & Format$(i, "000") & ".png"
                sld.Export exportFilePath, "PNG", exportWidth, exportHeight
                exportedCount = exportedCount + 1
            End If
        End If
    Next sld
    PL_ClearStatusBar
    PL_SetScreenUpdating True

    If bCanceled Then
        PL_ReportResult "Canceled", False
        PL_MsgBox "Image export was canceled by the user." & vbCrLf & vbCrLf & _
                  exportedCount & " slide(s) were exported before cancellation." & vbCrLf & _
                  "Output folder:" & vbCrLf & runFolderPath, _
                  vbInformation, "Export Images"
        Shell "explorer.exe """ & runFolderPath & """", vbNormalFocus
    ElseIf exportedCount = 0 Then
        PL_MsgBox "No visible slides were exported." & vbCrLf & vbCrLf & _
               "An empty export folder was created at:" & vbCrLf & runFolderPath, _
               vbExclamation, "Export Images"
    Else
        PL_ReportResult "Export: " & CStr(exportedCount) & " slides"
        PL_MsgBox CStr(exportedCount) & " visible slide(s) were exported." & vbCrLf & vbCrLf & _
               "Output folder:" & vbCrLf & runFolderPath & vbCrLf & vbCrLf & _
               "The active presentation was not saved or changed.", _
               vbInformation, "Export Images"
        Shell "explorer.exe """ & runFolderPath & """", vbNormalFocus
    End If

CleanExit:
    PL_ClearStatusBar
    PL_SetScreenUpdating True
    Set selectedIndices = Nothing
    Set objFSO = Nothing
    Set pres = Nothing
    Exit Sub

ErrHandler:
    PL_ClearStatusBar
    MsgBox "Error #" & Err.Number & vbCrLf & Err.Description, vbCritical, cRoutine
    Resume CleanExit
End Sub

' Creates a unique run folder without deleting or overwriting an earlier export.
Private Function CreateUniqueExportFolder(ByVal objFSO As Object, ByVal rootPath As String, _
                                          ByVal presentationBaseName As String) As String
    Const cMAX_ATTEMPTS As Long = 100
    Dim baseFolderName As String
    Dim candidatePath As String
    Dim attempt As Long

    baseFolderName = presentationBaseName & "_" & Format$(Now, "yyyymmdd_hhnnss")

    For attempt = 0 To cMAX_ATTEMPTS
        If attempt = 0 Then
            candidatePath = rootPath & "\" & baseFolderName
        Else
            candidatePath = rootPath & "\" & baseFolderName & "_" & Format$(attempt, "00")
        End If

        If Not objFSO.FolderExists(candidatePath) Then
            objFSO.CreateFolder candidatePath
            CreateUniqueExportFolder = candidatePath
            Exit Function
        End If
    Next attempt
End Function

Private Function GetSafePresentationBaseName(ByVal pres As Presentation) As String
    Dim rawName As String
    Dim dotPosition As Long

    rawName = pres.Name
    dotPosition = InStrRev(rawName, ".")
    If dotPosition > 1 Then rawName = Left(rawName, dotPosition - 1)
    If Trim$(rawName) = "" Then rawName = "Presentation"

    GetSafePresentationBaseName = PL_SanitizeFileName(rawName)
End Function

' =====================================================================
' Copy Slide as PNG (clipboard only - the presentation is not changed)
' =====================================================================
Public Sub CopyCurrentSlideAsPng(Optional ByVal explicitWidth As Long = 0)
    Const cRoutine As String = "CopyCurrentSlideAsPng"
    On Error GoTo ErrHandler

    ' Width (g_lWidth) and PNG/JPG (g_bHighQuality) are ribbon state; make sure it
    ' is initialized when the macro is run directly rather than from the ribbon.
    Call EnsureInitialized

    If Presentations.Count = 0 Then
        PL_MsgBox "No presentation is currently open.", vbExclamation, "Error"
        Exit Sub
    End If

    Dim sld As Slide
    Dim objFSO As Object
    Dim tempPngPath As String

    ' Same slide resolution as Apply Font > Current Slide Only.
    On Error Resume Next
    Set sld = ActiveWindow.View.Slide
    If sld Is Nothing Then Set sld = ActiveWindow.Selection.SlideRange(1)
    On Error GoTo ErrHandler

    If sld Is Nothing Then
        PL_MsgBox "Please open or select the slide you want to copy.", vbExclamation, "No Current Slide"
        Exit Sub
    End If

    Dim pres As Presentation
    Set pres = sld.Parent

    Dim clipWidth As Long
    If explicitWidth > 0 Then
        clipWidth = explicitWidth
    Else
        clipWidth = g_lWidth
    End If
    If clipWidth <= 0 Then clipWidth = 1000

    Dim exportHeight As Long
    exportHeight = CLng(clipWidth * (pres.PageSetup.SlideHeight / pres.PageSetup.SlideWidth))

    Dim imgFormat As String
    Dim imgExt As String
    If g_bHighQuality Then
        imgFormat = "PNG"
        imgExt = ".png"
    Else
        imgFormat = "JPG"
        imgExt = ".jpg"
    End If

    Set objFSO = CreateObject("Scripting.FileSystemObject")
    tempPngPath = objFSO.GetSpecialFolder(2) & "\PLTools_SlideCopy_" & _
                  objFSO.GetBaseName(objFSO.GetTempName()) & imgExt

    Dim outlineSourcePath As String
    Dim tempPres As Presentation
    Dim tempSlide As Slide
    Dim outlinePicture As Shape
    Dim outlineShape As Shape
    Dim outlineWeight As Single
    Dim outlineInset As Single

    If g_bOutline Then
        outlineSourcePath = objFSO.GetParentFolderName(tempPngPath) & "\" & _
                            objFSO.GetBaseName(tempPngPath) & "_source" & imgExt
        sld.Export outlineSourcePath, imgFormat, clipWidth, exportHeight

        Set tempPres = Presentations.Add(msoFalse)
        tempPres.PageSetup.SlideWidth = pres.PageSetup.SlideWidth
        tempPres.PageSetup.SlideHeight = pres.PageSetup.SlideHeight
        Set tempSlide = tempPres.Slides.Add(tempPres.Slides.Count + 1, ppLayoutBlank)

        Set outlinePicture = tempSlide.Shapes.AddPicture( _
            outlineSourcePath, msoFalse, msoTrue, 0, 0, _
            tempPres.PageSetup.SlideWidth, tempPres.PageSetup.SlideHeight)

        ' PowerPoint line weights are measured in points. Scale the outline to
        ' one exported pixel and inset it so the complete stroke stays visible.
        outlineWeight = CSng(tempPres.PageSetup.SlideWidth / clipWidth)
        outlineInset = outlineWeight / 2!
        Set outlineShape = tempSlide.Shapes.AddShape( _
            msoShapeRectangle, outlineInset, outlineInset, _
            tempPres.PageSetup.SlideWidth - outlineWeight, _
            tempPres.PageSetup.SlideHeight - outlineWeight)
        With outlineShape
            .Fill.Visible = msoFalse
            .Line.Visible = msoTrue
            .Line.ForeColor.RGB = RGB(220, 220, 220)
            .Line.Weight = outlineWeight
        End With

        tempSlide.Export tempPngPath, imgFormat, clipWidth, exportHeight

        tempPres.Saved = True
        tempPres.Close
        Set tempPres = Nothing
    Else
        sld.Export tempPngPath, imgFormat, clipWidth, exportHeight
    End If

    If Not CopyPngFileToClipboard(tempPngPath) Then
        Err.Raise vbObjectError + 720, cRoutine, _
                  "The clipboard is busy or the image could not be prepared. Please try again."
    End If

    PL_ReportResult "Slide " & CStr(sld.SlideIndex) & " copied"

CleanExit:
    On Error Resume Next
    If Not tempPres Is Nothing Then
        tempPres.Saved = True
        tempPres.Close
        Set tempPres = Nothing
    End If
    If Not objFSO Is Nothing Then
        If outlineSourcePath <> "" Then
            If objFSO.FileExists(outlineSourcePath) Then objFSO.DeleteFile outlineSourcePath, True
        End If
        If tempPngPath <> "" Then
            If objFSO.FileExists(tempPngPath) Then objFSO.DeleteFile tempPngPath, True
        End If
    End If
    Set objFSO = Nothing
    On Error GoTo 0
    Exit Sub

ErrHandler:
    PL_MsgBox "Could not copy the slide." & vbCrLf & vbCrLf & _
              "Error #" & Err.Number & vbCrLf & Err.Description, vbExclamation, cRoutine
    Resume CleanExit
End Sub

' Places an image file on the clipboard in two formats: CF_BITMAP for classic
' applications, and the registered "PNG" (or "JFIF" for JPG) format that
' browsers, Teams and Office prefer.
Private Function CopyPngFileToClipboard(ByVal pngPath As String) As Boolean
#If VBA7 Then
    Dim gdipToken As LongPtr
    Dim gdipBitmap As LongPtr
    Dim hDibSection As LongPtr
    Dim hBitmap As LongPtr
    Dim hPngData As LongPtr
    Dim pngPointer As LongPtr
#Else
    Dim gdipToken As Long
    Dim gdipBitmap As Long
    Dim hDibSection As Long
    Dim hBitmap As Long
    Dim hPngData As Long
    Dim pngPointer As Long
#End If
    Dim startupInput As GdiplusStartupInput
    Dim pngBytes() As Byte
    Dim pngLength As Long
    Dim pngFormat As Long
    Dim attempt As Long
    Dim clipboardOpen As Boolean
    Dim isPngFile As Boolean

    On Error GoTo Cleanup

    If Not ReadFileBytes(pngPath, pngBytes) Then GoTo Cleanup
    pngLength = UBound(pngBytes) - LBound(pngBytes) + 1
    isPngFile = (LCase$(Right$(pngPath, 4)) = ".png")

    startupInput.GdiplusVersion = 1
    If GdiplusStartup(gdipToken, startupInput, 0) <> 0 Then
        gdipToken = 0
        GoTo Cleanup
    End If
    If GdipCreateBitmapFromFile(StrPtr(pngPath), gdipBitmap) = 0 Then
        If GdipCreateHBITMAPFromBitmap(gdipBitmap, hDibSection, &HFFFFFFFF) <> 0 Then hDibSection = 0
        GdipDisposeImage gdipBitmap
        gdipBitmap = 0
    End If
    If hDibSection = 0 Then GoTo Cleanup

    ' CF_BITMAP expects a device-dependent bitmap; GDI+ returns a DIB section.
    hBitmap = CopyImage(hDibSection, cIMAGE_BITMAP, 0, 0, 0)
    If hBitmap = 0 Then GoTo Cleanup

    hPngData = GlobalAlloc(cGMEM_MOVEABLE, pngLength)
    If hPngData <> 0 Then
        pngPointer = GlobalLock(hPngData)
        If pngPointer <> 0 Then
            RtlMoveMemory pngPointer, pngBytes(LBound(pngBytes)), pngLength
            GlobalUnlock hPngData
        Else
            GlobalFree hPngData
            hPngData = 0
        End If
    End If

    ' OpenClipboard needs an owner window: with a NULL owner, EmptyClipboard
    ' clears the owner and every SetClipboardData call then fails.
    For attempt = 1 To cCLIPBOARD_OPEN_ATTEMPTS
        If OpenClipboard(PL_PowerPointWindowHandle()) <> 0 Then
            clipboardOpen = True
            Exit For
        End If
        Sleep 50
    Next attempt
    If Not clipboardOpen Then GoTo Cleanup

    EmptyClipboard
    ' The system owns a handle once SetClipboardData accepts it.
    If SetClipboardData(cCF_BITMAP, hBitmap) <> 0 Then
        hBitmap = 0
        CopyPngFileToClipboard = True
    End If
    If hPngData <> 0 Then
        If isPngFile Then
            pngFormat = RegisterClipboardFormatW(StrPtr("PNG"))
        Else
            pngFormat = RegisterClipboardFormatW(StrPtr("JFIF"))
        End If
        If pngFormat <> 0 Then
            If SetClipboardData(pngFormat, hPngData) <> 0 Then hPngData = 0
        End If
    End If

Cleanup:
    On Error Resume Next
    If clipboardOpen Then CloseClipboard
    If gdipBitmap <> 0 Then GdipDisposeImage gdipBitmap
    If gdipToken <> 0 Then GdiplusShutdown gdipToken
    If hDibSection <> 0 Then DeleteObject hDibSection
    If hBitmap <> 0 Then DeleteObject hBitmap
    If hPngData <> 0 Then GlobalFree hPngData
    On Error GoTo 0
End Function

' ADODB.Stream rather than VBA Open so paths outside the ANSI code page work.
Private Function ReadFileBytes(ByVal filePath As String, ByRef bytes() As Byte) As Boolean
    Dim stream As Object
    On Error GoTo SafeExit

    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 1 ' adTypeBinary
    stream.Open
    stream.LoadFromFile filePath
    If stream.Size > 0 Then
        bytes = stream.Read
        ReadFileBytes = True
    End If

SafeExit:
    On Error Resume Next
    If Not stream Is Nothing Then stream.Close
    On Error GoTo 0
End Function
