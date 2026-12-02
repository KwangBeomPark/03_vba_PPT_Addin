Attribute VB_Name = "Mod01_sendingEmail"
Option Explicit


'====================================================================
' [Main Engine] Processing logic and size validation
'====================================================================
' bPromptBody   - Retained for compatibility with older callers; body prompts are no longer shown.
'                 The email body always uses sBodyOverride.
' sRecipientsOverride - When non-empty, used as the "To" list instead of sender+CC.
' sCcList       - When non-empty, sent as the actual "Cc" header.
'====================================================================
Public Sub ppt_MainEngine(ByVal lTargetWidth As Long, ByVal bDrawOutline As Boolean, ByVal bAttachPPT As Boolean, _
                          Optional ByVal sEmailSubject As String = "", Optional ByVal bPromptBody As Boolean = False, _
                          Optional ByVal sBodyOverride As String = "", Optional ByVal sRecipientsOverride As String = "", _
                          Optional ByVal sSlideNumbers As String = "", Optional ByVal bHighQuality As Boolean = True, _
                          Optional ByVal sCcList As String = "")
    Const cRoutine As String = "ppt_MainEngine"
    On Error GoTo ErrHandler

    ' Defensive: Check if any presentation is open
    If Presentations.Count = 0 Then
        PL_MsgBox "No presentation is currently open.", vbExclamation, "Error"
        Exit Sub
    End If

    Dim pres As Presentation: Set pres = ActivePresentation
    Dim sTimeStamp As String
    Dim sTempRoot As String, sTempFolder As String, sAttachPath As String

    ' Defensive: Error handling for FSO creation (e.g., restricted by IT policy)
    Dim objFSO As Object
    On Error Resume Next
    Set objFSO = CreateObject("Scripting.FileSystemObject")
    On Error GoTo ErrHandler

    If objFSO Is Nothing Then
        PL_MsgBox "Cannot initialize FileSystemObject." & vbCrLf & _
               "File system access may be blocked by a security policy or antivirus software.", vbCritical, "System Error"
        Exit Sub
    End If

    Dim colImages As Collection

    ' Defensive: Check if PPT needs to be saved before attaching
    If bAttachPPT Then
        If pres.Path = "" Then
            PL_MsgBox "To attach the original file, please save the PowerPoint file to your PC first.", vbExclamation, "Save Required"
            GoTo Finally
        End If
        If pres.Saved = msoFalse Then
            If PL_MsgBox("There are unsaved changes. Do you want to save the latest changes before attaching?", vbQuestion + vbYesNo, "Unsaved Changes") = vbYes Then
                pres.Save
            Else
                PL_MsgBox "Email sending cancelled.", vbInformation, "Cancelled"
                GoTo Finally
            End If
        End If
    End If

    ' 1 & 2. Environment setup (Use Windows TEMP path to avoid OneDrive sync locks)
    sTempRoot = Environ("TEMP") & "\PPT_Capture_Temp"

    Dim sSubject As String
    If sEmailSubject = "" Then
        sSubject = PL_GetDefaultSubject(pres)
    Else
        sSubject = sEmailSubject
    End If

    Dim sBodyMessage As String
    sBodyMessage = sBodyOverride

    sTimeStamp = Format(Now, "yyyy-mm-dd_hhnnss")
    sTempFolder = sTempRoot & "\" & sTimeStamp

    If Not objFSO.FolderExists(sTempRoot) Then objFSO.CreateFolder sTempRoot
    If Not objFSO.FolderExists(sTempFolder) Then objFSO.CreateFolder sTempFolder

    ' 2-1. Garbage Collection: Clean up abandoned old temp folders
    Call ppt_CleanupOldTempFolders(sTempRoot, objFSO, sTempFolder)

    If bAttachPPT Then
        sAttachPath = sTempFolder & "\" & PL_SanitizeFileName(pres.Name)
        pres.SaveCopyAs sAttachPath
    End If

    ' 3. Extract slide images (filtered by sSlideNumbers if provided)
    Set colImages = ppt_ExportProcess(pres, lTargetWidth, sTempFolder, sSlideNumbers, bHighQuality)

    If colImages Is Nothing Then GoTo Finally ' Defensive abort
    If colImages.Count = 0 Then
        PL_MsgBox "No valid slides to send." & vbCrLf & "(They might be hidden, not selected, or an error occurred.)", vbExclamation, "Warning"
        GoTo Finally
    End If

    ' 4. Size calculation and limitation logic
    Dim dblTotalSizeMB As Double
    Dim vPath As Variant
    Dim dblBytes As Double

    For Each vPath In colImages
        dblBytes = dblBytes + objFSO.GetFile(vPath).Size
    Next vPath

    If bAttachPPT Then
        dblBytes = dblBytes + objFSO.GetFile(sAttachPath).Size
    End If

    ' Prevent Overflow Error using specific Long type marker (&)
    dblTotalSizeMB = dblBytes / (1024& * 1024&)

    ' Check size limits (block at 20MB)
    If dblTotalSizeMB >= 20 Then
        PL_MsgBox "Total size (images + attachments) is " & Format(dblTotalSizeMB, "0.0") & "MB, which exceeds the 20MB limit." & vbCrLf & _
               "Please select fewer slides or send manually via OneDrive link.", vbCritical, "Size Limit Exceeded"
        GoTo Finally
    ElseIf dblTotalSizeMB > 10 Then
        If PL_MsgBox("Total size is large (" & Format(dblTotalSizeMB, "0.0") & "MB)." & vbCrLf & _
                  "This might take longer to send or be rejected by the server." & vbCrLf & _
                  "Do you want to proceed?", vbExclamation + vbYesNo, "Large Attachment Warning") = vbNo Then
            GoTo Finally
        End If
    End If

    ' Keep UI responsive
    DoEvents

    ' 5. Send Email (Pass the user-configured subject and body)
    Call mail_SendCidEmail(sSubject, sBodyMessage, colImages, bDrawOutline, bAttachPPT, sAttachPath, sRecipientsOverride, sCcList)

Finally:
    ' Defensive: make sure the screen is repainting again and status bar is clear
    PL_ClearStatusBar
    PL_SetScreenUpdating True

    ' 6. Immediate deletion process and memory cleanup
    If Not objFSO Is Nothing Then
        If Len(sTempFolder) > 0 Then
            If objFSO.FolderExists(sTempFolder) Then
                On Error Resume Next
                objFSO.DeleteFolder sTempFolder, True
                On Error GoTo 0
            End If
        End If
        Set objFSO = Nothing
    End If

    Set pres = Nothing
    Set colImages = Nothing
    Exit Sub

ErrHandler:
    Dim sErrMsg As String
    sErrMsg = "An error occurred." & vbCrLf & _
              "- Location: " & cRoutine & vbCrLf & _
              "- Code: " & Err.Number & vbCrLf & _
              "- Details: " & Err.Description
    PL_MsgBox sErrMsg, vbCritical, "PL Tools Error"
    Resume Finally
End Sub

'====================================================================
' [Internal] Garbage Collection for Temp Folders
'====================================================================
Private Sub ppt_CleanupOldTempFolders(ByVal sRootFolder As String, ByVal objFSO As Object, ByVal sCurrentTimeStampFolder As String)
    On Error Resume Next
    Dim rootFolderObj As Object
    Dim subFolder As Object

    If Not objFSO.FolderExists(sRootFolder) Then Exit Sub

    Set rootFolderObj = objFSO.GetFolder(sRootFolder)

    For Each subFolder In rootFolderObj.SubFolders
        ' Do not delete the folder we are currently using
        If LCase(subFolder.Path) <> LCase(sCurrentTimeStampFolder) Then
            Err.Clear
            objFSO.DeleteFolder subFolder.Path, True
        End If
    Next subFolder

    Set subFolder = Nothing
    Set rootFolderObj = Nothing
    On Error GoTo 0
End Sub

'====================================================================
' [Internal] Slide Extraction
'====================================================================
Private Function ppt_ExportProcess( _
    ByVal pres As Presentation, _
    ByVal lWidth As Long, _
    ByVal sFolder As String, _
    Optional ByVal sSlideNumbers As String = "", _
    Optional ByVal bHighQuality As Boolean = True) As Collection

    Dim col As New Collection
    Dim sld As Slide
    Dim expW As Long, expH As Long
    Dim sPath As String
    Dim selectedIndices As Object
    Dim idx As Long

    ' High quality = lossless PNG; low = smaller JPG for tighter email size.
    Dim sFmt As String, sExt As String
    If bHighQuality Then
        sFmt = "PNG": sExt = "png"
    Else
        sFmt = "JPG": sExt = "jpg"
    End If

    ' Calculate target resolution (preserve slide aspect ratio)
    If lWidth = 0 Then
        expW = pres.PageSetup.SlideWidth * 2
    Else
        expW = lWidth
    End If
    expH = CLng(expW * (pres.PageSetup.SlideHeight / pres.PageSetup.SlideWidth))

    ' Determine which slides to export based on sSlideNumbers
    ' "All" = all visible slides; "1,2,3" = only those indices (1-based)
    Set selectedIndices = CreateObject("Scripting.Dictionary")

    If sSlideNumbers = "" Or LCase$(Trim$(sSlideNumbers)) = "all" Then
        ' Export all visible slides
        For idx = 1 To pres.Slides.Count
            selectedIndices(CStr(idx)) = True
        Next idx
    Else
        ' Parse comma-separated slide numbers
        Dim parts() As String
        parts = Split(sSlideNumbers, ",")
        Dim part As String, slideIdx As Long

        Dim idx2 As Long
        For idx2 = LBound(parts) To UBound(parts)
            part = Trim$(parts(idx2))
            If part <> "" And Not (part Like "*[!0-9]*") Then
                slideIdx = CLng(part)
                If slideIdx >= 1 And slideIdx <= pres.Slides.Count Then
                    selectedIndices(CStr(slideIdx)) = True
                End If
            End If
        Next idx2
    End If

    ' Loop and export
    PL_SetScreenUpdating False
    Dim exportedSoFar As Long
    exportedSoFar = 0
    For idx = 1 To pres.Slides.Count
        Set sld = pres.Slides(idx)

        ' Skip if not in the selected indices
        If selectedIndices.Exists(CStr(idx)) Then
            ' Ensure the slide is not hidden before exporting
            If sld.SlideShowTransition.Hidden = msoFalse Then
                DoEvents ' Keep UI responsive
                exportedSoFar = exportedSoFar + 1
                PL_UpdateStatusBar "PL Tools: Exporting slide " & CStr(idx) & "..."

                sPath = sFolder & "\Slide_" & Format(idx, "000") & "." & sExt

                ' Defensive: Catch potential export failures
                On Error Resume Next
                Err.Clear
                sld.Export sPath, sFmt, expW, expH
                If Err.Number = 0 Then
                    col.Add sPath
                End If
                On Error GoTo 0
            End If
        End If
    Next idx
    PL_ClearStatusBar
    PL_SetScreenUpdating True

    Set ppt_ExportProcess = col
    Set selectedIndices = Nothing
End Function

'====================================================================
' [Helper] File name sanitizer for temporary attachments
'====================================================================
Private Function BuildSafeFileName(ByVal sFileName As String) As String
    BuildSafeFileName = PL_SanitizeFileName(sFileName)
End Function

'====================================================================
' [Helper] Unicode-safe MIME headers for file attachments
' CDO writes attachment parameter values without a reliable charset marker.
' Emit an RFC 2231 UTF-8 parameter plus an encoded-word compatibility value.
' CDO decodes one MIME-word layer while serializing header parameters, so the
' value is deliberately wrapped once more to leave a valid UTF-8 MIME-word on
' the wire instead of converting Korean characters to question marks.
'====================================================================
Public Sub Mail_AddUnicodeSafeAttachment(ByVal message As Object, ByVal filePath As String)
    Dim attachmentPart As Object

    Set attachmentPart = message.AddAttachment(filePath)
    With attachmentPart.Fields
        .Item("urn:schemas:mailheader:content-disposition") = _
            Mail_BuildAttachmentContentDisposition(Mail_GetFileName(filePath))
        .Item("urn:schemas:mailheader:content-type") = _
            Mail_BuildAttachmentContentType(filePath)
        .Update
    End With

    Set attachmentPart = Nothing
End Sub

Public Function Mail_BuildAttachmentContentDisposition(ByVal fileName As String) As String
    Dim safeName As String
    safeName = PL_SanitizeFileName(fileName)

    Mail_BuildAttachmentContentDisposition = "attachment; " & _
                                             Mail_BuildMimeNameParameter("filename", safeName)
End Function

Public Function Mail_BuildAttachmentContentType(ByVal filePath As String) As String
    Dim safeName As String
    safeName = PL_SanitizeFileName(Mail_GetFileName(filePath))

    Mail_BuildAttachmentContentType = Mail_GetAttachmentMediaType(filePath) & "; " & _
                                      Mail_BuildMimeNameParameter("name", safeName)
End Function

Private Function Mail_BuildMimeNameParameter(ByVal parameterName As String, ByVal fileName As String) As String
    Dim compatibilityValue As String
    Dim encodedRfc2231 As String

    If Not Mail_HasNonAscii(fileName) Then
        Mail_BuildMimeNameParameter = parameterName & "=""" & fileName & """"
        Exit Function
    End If

    compatibilityValue = Mail_EncodeFileNameForCdo(fileName)
    encodedRfc2231 = Mail_PercentEncodeUtf8(fileName)

    Mail_BuildMimeNameParameter = parameterName & "=""" & compatibilityValue & """; " & _
                                  parameterName & "*=UTF-8''" & encodedRfc2231
End Function

Private Function Mail_EncodeFileNameForCdo(ByVal fileName As String) As String
    Dim encodedWord As String

    On Error GoTo UseAsciiFallback

    encodedWord = EncodeSubjectUTF8(fileName)
    If Left$(encodedWord, 2) <> "=?" Then GoTo UseAsciiFallback

    Mail_EncodeFileNameForCdo = "=?us-ascii?B?" & _
                                Mail_Base64EncodeAscii(encodedWord) & "?="
    Exit Function

UseAsciiFallback:
    Mail_EncodeFileNameForCdo = Mail_GetAsciiAttachmentFallback(fileName)
End Function

Private Function Mail_Base64EncodeAscii(ByVal value As String) As String
    Dim dom As Object
    Dim elem As Object
    Dim asciiBytes() As Byte
    Dim i As Long
    Dim charCode As Long

    If value = "" Then Exit Function

    ReDim asciiBytes(0 To Len(value) - 1)
    For i = 1 To Len(value)
        charCode = AscW(Mid$(value, i, 1))
        If charCode < 0 Or charCode > 127 Then
            Err.Raise vbObjectError + 512, "Mail_Base64EncodeAscii", _
                      "The MIME compatibility value contains non-ASCII characters."
        End If
        asciiBytes(i - 1) = CByte(charCode)
    Next i

    Set dom = CreateObject("MSXML2.DOMDocument")
    Set elem = dom.createElement("b64")
    elem.DataType = "bin.base64"
    elem.nodeTypedValue = asciiBytes

    Mail_Base64EncodeAscii = Replace(elem.Text, vbCr, "")
    Mail_Base64EncodeAscii = Replace(Mail_Base64EncodeAscii, vbLf, "")

    Set elem = Nothing
    Set dom = Nothing
End Function

Private Function Mail_GetFileName(ByVal filePath As String) As String
    Dim separatorPosition As Long
    separatorPosition = InStrRev(filePath, "\")
    If separatorPosition = 0 Then separatorPosition = InStrRev(filePath, "/")

    If separatorPosition > 0 Then
        Mail_GetFileName = Mid$(filePath, separatorPosition + 1)
    Else
        Mail_GetFileName = filePath
    End If
End Function

Private Function Mail_GetAttachmentMediaType(ByVal filePath As String) As String
    Dim extensionPosition As Long
    Dim extensionName As String

    extensionPosition = InStrRev(filePath, ".")
    If extensionPosition > 0 Then extensionName = LCase$(Mid$(filePath, extensionPosition))

    Select Case extensionName
        Case ".pptx"
            Mail_GetAttachmentMediaType = "application/vnd.openxmlformats-officedocument.presentationml.presentation"
        Case ".pptm"
            Mail_GetAttachmentMediaType = "application/vnd.ms-powerpoint.presentation.macroEnabled.12"
        Case ".ppam"
            Mail_GetAttachmentMediaType = "application/vnd.ms-powerpoint.addin.macroEnabled.12"
        Case ".ppt"
            Mail_GetAttachmentMediaType = "application/vnd.ms-powerpoint"
        Case Else
            Mail_GetAttachmentMediaType = "application/octet-stream"
    End Select
End Function

Private Function Mail_GetAsciiAttachmentFallback(ByVal fileName As String) As String
    Dim extensionPosition As Long
    Dim extensionName As String

    extensionPosition = InStrRev(fileName, ".")
    If extensionPosition > 0 Then
        extensionName = Mid$(fileName, extensionPosition)
        If Mail_HasNonAscii(extensionName) Then extensionName = ""
    End If

    Mail_GetAsciiAttachmentFallback = "Presentation" & extensionName
End Function

Private Function Mail_HasNonAscii(ByVal value As String) As Boolean
    Dim i As Long
    Dim charCode As Long

    For i = 1 To Len(value)
        charCode = AscW(Mid$(value, i, 1))
        If charCode < 0 Or charCode > 127 Then
            Mail_HasNonAscii = True
            Exit Function
        End If
    Next i
End Function

Private Function Mail_PercentEncodeUtf8(ByVal value As String) As String
    Dim stream As Object
    Dim utf8Bytes As Variant
    Dim i As Long
    Dim byteValue As Long
    Dim encoded As String
    Dim savedErrNumber As Long
    Dim savedErrDescription As String

    On Error GoTo EncodeFailed

    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2 ' adTypeText
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText value
    stream.Position = 0
    stream.Type = 1 ' adTypeBinary
    stream.Position = 3 ' Skip UTF-8 BOM (EF BB BF)
    utf8Bytes = stream.Read
    stream.Close
    Set stream = Nothing

    For i = LBound(utf8Bytes) To UBound(utf8Bytes)
        byteValue = CLng(utf8Bytes(i))
        If (byteValue >= 48 And byteValue <= 57) Or _
           (byteValue >= 65 And byteValue <= 90) Or _
           (byteValue >= 97 And byteValue <= 122) Or _
           byteValue = 45 Or byteValue = 46 Or byteValue = 95 Then
            encoded = encoded & Chr$(byteValue)
        Else
            encoded = encoded & "%" & Right$("0" & Hex$(byteValue), 2)
        End If
    Next i

    Mail_PercentEncodeUtf8 = encoded
    Exit Function

EncodeFailed:
    savedErrNumber = Err.Number
    savedErrDescription = Err.Description
    On Error Resume Next
    If Not stream Is Nothing Then
        If stream.State <> 0 Then stream.Close
    End If
    Set stream = Nothing
    On Error GoTo 0
    Err.Raise savedErrNumber, "Mail_PercentEncodeUtf8", savedErrDescription
End Function

'====================================================================
' [Internal] Send CID Email
'====================================================================
Private Sub mail_SendCidEmail(ByVal sSubjectName As String, ByVal sBodyMessage As String, ByVal colImages As Collection, _
                              ByVal bDrawOutline As Boolean, ByVal bAttachPPT As Boolean, Optional ByVal sAttachPath As String = "", _
                              Optional ByVal sRecipientsOverride As String = "", Optional ByVal sCcList As String = "")
    Const cRoutine As String = "mail_SendCidEmail"
    Dim CDOConfig As Object, CDOMessage As Object
    Dim htmlBody As String, vPath As Variant, sFile As String
    Dim sEmailRecipients As String, sFromEmail As String, sBorderStyle As String
    Dim sSMTPServer As String
    Dim lSMTPPort As Long
    ' Sender from AutoConfig. Send to me mails the sender only; Send via Notes
    ' passes its own [TO] list as the override.
    sFromEmail = AutoConfig_GetSenderEmail()

    If Trim$(sRecipientsOverride) <> "" Then
        sEmailRecipients = sRecipientsOverride
    Else
        sEmailRecipients = sFromEmail
    End If

    sSMTPServer = Settings_GetSMTPServer()
    lSMTPPort = Settings_GetSMTPPort()

    If Trim$(sFromEmail) = "" Or Trim$(sSMTPServer) = "" Then
        PL_MsgBox "Email settings are incomplete." & vbCrLf & _
               "Please set Email Domain and SMTP Server in Developer > PL Tools Settings.", _
               vbExclamation, "Email Settings Required"
        Exit Sub
    End If

    ' Configure border style based on user parameter
    If bDrawOutline Then
        sBorderStyle = "border:1px solid #ddd;"
    Else
        sBorderStyle = "border:none;"
    End If

    ' 1. Construct HTML Body (encode user text to avoid broken markup)
    htmlBody = "<html><body style='font-family:Malgun Gothic; font-size:10pt;'>"
    If Len(Trim(sBodyMessage)) > 0 Then
        ' Normalize all line-break flavors to <br> so multi-line bodies render fully.
        Dim sBodyHtml As String
        sBodyHtml = PL_HtmlEncode(sBodyMessage)
        sBodyHtml = Replace(sBodyHtml, vbCrLf, vbLf)
        sBodyHtml = Replace(sBodyHtml, vbCr, vbLf)
        sBodyHtml = Replace(sBodyHtml, vbLf, "<br>")
        ' No divider rule: text flows directly into the images below.
        htmlBody = htmlBody & "<p style='margin:0 0 12px 0;'>" & sBodyHtml & "</p>"
    End If

    For Each vPath In colImages
        sFile = Mid(vPath, InStrRev(vPath, "\") + 1)
        ' Apply the dynamic border style
        htmlBody = htmlBody & "<img src='cid:" & sFile & "' style='max-width:100%; " & sBorderStyle & "'><br><br>"
    Next vPath
    htmlBody = htmlBody & "</body></html>"

    ' 2. Configure CDO Settings
    On Error GoTo CdoErrHandler
    Set CDOConfig = CreateObject("CDO.Configuration")
    With CDOConfig.Fields
        .Item("http://schemas.microsoft.com/cdo/configuration/sendusing") = 2
        .Item("http://schemas.microsoft.com/cdo/configuration/smtpserver") = sSMTPServer
        .Item("http://schemas.microsoft.com/cdo/configuration/smtpserverport") = lSMTPPort
        .Item("http://schemas.microsoft.com/cdo/configuration/smtpusessl") = False
        .Update
    End With

    ' 3. Build & Send Email Message
    Set CDOMessage = CreateObject("CDO.Message")
    With CDOMessage
        Set .Configuration = CDOConfig

        .To = sEmailRecipients
        If Trim$(sCcList) <> "" Then .Cc = sCcList
        .From = sFromEmail
        .Subject = EncodeSubjectUTF8(sSubjectName)

        ' Assign body first, then set charset
        .htmlBody = htmlBody
        .HTMLBodyPart.Charset = "utf-8"

        ' Attach images and link them via Content-ID
        For Each vPath In colImages
            sFile = Mid(vPath, InStrRev(vPath, "\") + 1)
            With .AddAttachment(CStr(vPath))
                .Fields.Item("urn:schemas:mailheader:content-id") = "<" & sFile & ">"
                .Fields.Item("urn:schemas:mailheader:content-disposition") = "inline"
                .Fields.Update
            End With
        Next vPath

        If bAttachPPT Then
            If Len(Trim$(sAttachPath)) = 0 Then
                Err.Raise vbObjectError + 510, cRoutine, "Attachment file path is empty."
            End If
            Mail_AddUnicodeSafeAttachment CDOMessage, sAttachPath
        End If

        .Send
    End With

    PL_MsgBox "Email sent successfully.", vbInformation, "Success"

CdoCleanup:
    Set CDOMessage = Nothing
    Set CDOConfig = Nothing
    Exit Sub

CdoErrHandler:
    Dim sReason As String
    Dim lErrNum As Long
    lErrNum = Err.Number

    Select Case lErrNum
        Case -2147220973 ' 80040213: The transport failed to connect to the server
            sReason = "Failed to connect to the SMTP server (offline, firewall block, or wrong port)."
        Case -2147220975 ' 80040211: The message could not be sent to the SMTP server.
            sReason = "The message could not be sent to the SMTP server (wrong server address, etc.)."
        Case -2147220978 ' 8004020E: The sender address was rejected by the server
            sReason = "The sender address was rejected by the mail server (authentication required or invalid domain)."
        Case -2147220960 ' 80040220: The "SendUsing" configuration value is invalid.
            sReason = "The email transport (SendUsing) configuration is invalid."
        Case Else
            sReason = "An unknown error occurred."
    End Select

    Dim sErrMsg As String
    sErrMsg = "Failed to send the email." & vbCrLf & vbCrLf & _
              "- Cause: " & sReason & vbCrLf & _
              "- Location: " & cRoutine & vbCrLf & _
              "- Error code: " & CStr(lErrNum) & vbCrLf & _
              "- Details: " & Err.Description & vbCrLf & vbCrLf & _
              "[SMTP Server] " & sSMTPServer & ":" & CStr(lSMTPPort)

    PL_MsgBox sErrMsg, vbCritical, "Email Sending Error"
    Resume CdoCleanup
End Sub

'====================================================================
' [Helper] Encode Subject to UTF-8 Base64 MIME format to prevent Korean mojibake
'====================================================================
Private Function EncodeSubjectUTF8(ByVal subject As String) As String
    If subject = "" Then
        EncodeSubjectUTF8 = ""
        Exit Function
    End If

    ' Check if subject contains non-ASCII characters
    Dim i As Long
    Dim hasNonAscii As Boolean
    hasNonAscii = False
    For i = 1 To Len(subject)
        If AscW(Mid(subject, i, 1)) > 127 Or AscW(Mid(subject, i, 1)) < 0 Then
            hasNonAscii = True
            Exit For
        End If
    Next i

    If Not hasNonAscii Then
        EncodeSubjectUTF8 = subject
        Exit Function
    End If

    ' Convert Unicode string to UTF-8 byte array using ADODB.Stream
    Dim stream As Object
    Dim dom As Object
    Dim elem As Object
    Dim binaryData() As Byte

    On Error GoTo EncodeCleanup

    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2 ' adTypeText
    stream.Charset = "utf-8"
    stream.Open
    stream.WriteText subject

    stream.Position = 0
    stream.Type = 1 ' adTypeBinary

    ' Skip UTF-8 BOM (EF BB BF) if it exists
    Dim totalBytes As Long
    totalBytes = stream.Size

    If totalBytes >= 3 Then
        Dim bomBytes() As Byte
        bomBytes = stream.Read(3)
        ' Check if it is indeed UTF-8 BOM
        If bomBytes(0) = &HEF And bomBytes(1) = &HBB And bomBytes(2) = &HBF Then
            If totalBytes > 3 Then
                binaryData = stream.Read()
            Else
                ReDim binaryData(0)
            End If
        Else
            ' No BOM, reset stream and read all
            stream.Position = 0
            binaryData = stream.Read()
        End If
    Else
        stream.Position = 0
        binaryData = stream.Read()
    End If
    stream.Close
    Set stream = Nothing

    ' Convert binaryData to Base64 using MSXML
    Set dom = CreateObject("MSXML2.DOMDocument")
    Set elem = dom.createElement("b64")
    elem.DataType = "bin.base64"
    elem.nodeTypedValue = binaryData

    Dim b64String As String
    b64String = Replace(elem.Text, vbCr, "")
    b64String = Replace(b64String, vbLf, "")

    EncodeSubjectUTF8 = "=?utf-8?B?" & b64String & "?="

    Set elem = Nothing
    Set dom = Nothing
    Exit Function

EncodeCleanup:
    ' Ensure Stream is always closed and COM objects are released
    On Error Resume Next
    If Not stream Is Nothing Then
        If stream.State <> 0 Then stream.Close
        Set stream = Nothing
    End If
    Set elem = Nothing
    Set dom = Nothing
    On Error GoTo 0
    ' Fallback: return raw subject (may have mojibake but won't crash)
    EncodeSubjectUTF8 = subject
End Function
