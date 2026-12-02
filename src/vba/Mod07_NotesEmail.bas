Attribute VB_Name = "Mod07_NotesEmail"
Option Explicit

'====================================================================
' [Notes Email Config] Store email-sending settings as a human-editable,
' structured text block in the notes of Slide 1, 2, or 3, then send from it.
'
' Tag-based block format (delimited by [PL_TOOLS_EMAIL] ... [/PL_TOOLS_EMAIL]):
'
'   [PL_TOOLS_EMAIL]
'   [Mail]Sending Manager[/Mail]
'   [TO]
'   user1@corp.com
'   user2@corp.com
'   [/TO]
'   [CC]
'   cc@corp.com
'   [/CC]
'   [SUBJECT]
'   [PL Tool] Slide Capture - MyDeck
'   [/SUBJECT]
'   [SLIDES] 1-5 [/SLIDES]
'   [OUTLINE] False [/OUTLINE]
'   [ATTACH_PPT] False [/ATTACH_PPT]
'   [WIDTH] 1000 [/WIDTH]
'   [BODY]
'   Hello,
'   Please review the attached slides.
'   Thanks.
'   [/BODY]
'   [/PL_TOOLS_EMAIL]
'
' Backward compatibility:
' Key = Value lines (e.g. To = ..., Subject = ...) are also accepted.
'====================================================================

Public Type PLEmailConfig
    MailName As String
    ToList As String
    CcList As String
    Subject As String
    Body As String
    SlideNumbers As String
    DrawOutline As Boolean
    AttachPPT As Boolean
    SlideWidth As Long
End Type

Private Const cTAG_OPEN As String = "[PL_TOOLS_EMAIL]"
Private Const cTAG_CLOSE As String = "[/PL_TOOLS_EMAIL]"

' Tag constants
Private Const cTAG_MAIL_OPEN As String = "[MAIL]"
Private Const cTAG_MAIL_CLOSE As String = "[/MAIL]"
Private Const cTAG_TO_OPEN As String = "[TO]"
Private Const cTAG_TO_CLOSE As String = "[/TO]"
Private Const cTAG_CC_OPEN As String = "[CC]"
Private Const cTAG_CC_CLOSE As String = "[/CC]"
Private Const cTAG_SUBJ_OPEN As String = "[SUBJECT]"
Private Const cTAG_SUBJ_CLOSE As String = "[/SUBJECT]"
Private Const cTAG_SLIDES_OPEN As String = "[SLIDES]"
Private Const cTAG_SLIDES_CLOSE As String = "[/SLIDES]"
Private Const cTAG_SLIDENUMS_OPEN As String = "[SLIDENUMBERS]"
Private Const cTAG_SLIDENUMS_CLOSE As String = "[/SLIDENUMBERS]"
Private Const cTAG_OUTLINE_OPEN As String = "[OUTLINE]"
Private Const cTAG_OUTLINE_CLOSE As String = "[/OUTLINE]"
Private Const cTAG_DRAWOUTLINE_OPEN As String = "[DRAWOUTLINE]"
Private Const cTAG_DRAWOUTLINE_CLOSE As String = "[/DRAWOUTLINE]"
Private Const cTAG_ATTACH_OPEN As String = "[ATTACH_PPT]"
Private Const cTAG_ATTACH_CLOSE As String = "[/ATTACH_PPT]"
Private Const cTAG_ATTACHPPT_OPEN As String = "[ATTACHPPT]"
Private Const cTAG_ATTACHPPT_CLOSE As String = "[/ATTACHPPT]"
Private Const cTAG_WIDTH_OPEN As String = "[WIDTH]"
Private Const cTAG_WIDTH_CLOSE As String = "[/WIDTH]"
Private Const cTAG_SLIDEWIDTH_OPEN As String = "[SLIDEWIDTH]"
Private Const cTAG_SLIDEWIDTH_CLOSE As String = "[/SLIDEWIDTH]"
Private Const cTAG_BODY_OPEN As String = "[BODY]"
Private Const cTAG_BODY_CLOSE As String = "[/BODY]"

Public Const PL_NOTES_NOTFOUND As Long = 0
Public Const PL_NOTES_MALFORMED As Long = 1
Public Const PL_NOTES_OK As Long = 2

' Button ids for the Send via Notes dynamicMenu. They are generated at runtime
' rather than declared in ribbonManu.xml, so they are kept here as literals:
' OnAction_SendViaNotes routes on them, and the static checks scan for them.
Private Const cNOTES_BUTTON_IDS As String = "btnSendViaNotes1,btnSendViaNotes2,btnSendViaNotes3"
Private Const cCUSTOMUI_NS As String = "http://schemas.microsoft.com/office/2009/07/customui"

'====================================================================
' [Dynamic Ribbon Menu]
' Builds the Send via Notes menu contents. Office asks for this every time the
' menu is dropped (invalidateContentOnDrop), so the labels always describe the
' presentation currently in front of the user - including after they edit the
' notes by hand, or switch to a different deck.
'====================================================================
Public Function NotesEmail_BuildSendViaNotesMenu() As String
    Dim ids() As String
    ids = Split(cNOTES_BUTTON_IDS, ",")

    Dim s As String
    Dim i As Long
    Dim slideIndex As Long

    s = "<menu xmlns=""" & cCUSTOMUI_NS & """>"
    For i = LBound(ids) To UBound(ids)
        slideIndex = i + 1
        ' A single & in a menu label is a mnemonic ("R&D" would show as "R_D"),
        ' so a [Mail] name's ampersands are doubled before XML encoding.
        s = s & "<button id=""" & ids(i) & """" & _
                " label=""" & PL_XmlAttrEncode(Replace(NotesEmail_GetDynamicLabel(slideIndex), "&", "&&")) & """" & _
                " imageMso=""FileSendMenu""" & _
                " keytip=""" & CStr(slideIndex) & """" & _
                " onAction=""OnAction_SendViaNotes""" & _
                " supertip=""" & PL_XmlAttrEncode("Sends using the " & cTAG_OPEN & _
                    " config in Slide " & slideIndex & " notes.") & """/>"
    Next i
    s = s & "</menu>"

    NotesEmail_BuildSendViaNotesMenu = s
End Function

'====================================================================
' [Dynamic Ribbon Label]
' Returns the ribbon button label based on notes presence & [Mail] tag:
' - Empty / Missing: "1. SetUpNote"
' - Configured with [Mail]: "1. [To Manager]" (shortened from SendEmail)
' - Configured without [Mail]: "1. Send"
' Truncates safely to max 32 characters preserving Unicode (Korean).
'====================================================================
Public Function NotesEmail_GetDynamicLabel(ByVal slideIndex As Long) As String
    Dim fallbackLabel As String
    fallbackLabel = slideIndex & ". SetUpNote"

    On Error GoTo SafeExit

    If Presentations.Count = 0 Then
        NotesEmail_GetDynamicLabel = fallbackLabel
        Exit Function
    End If

    Dim pres As Presentation
    Set pres = ActivePresentation
    If pres Is Nothing Then
        NotesEmail_GetDynamicLabel = fallbackLabel
        Exit Function
    End If

    If pres.Slides.Count < slideIndex Then
        NotesEmail_GetDynamicLabel = fallbackLabel
        Exit Function
    End If

    Dim sld As Slide
    Set sld = pres.Slides(slideIndex)

    Dim notesText As String
    notesText = NotesEmail_ReadNotes(sld)

    Dim posB As Long, posE As Long
    posB = InStr(1, notesText, cTAG_OPEN, vbTextCompare)
    posE = InStr(1, notesText, cTAG_CLOSE, vbTextCompare)

    If posB = 0 Or posE = 0 Or posE <= posB Then
        NotesEmail_GetDynamicLabel = fallbackLabel
        Exit Function
    End If

    ' Extract inner text
    Dim inner As String
    inner = Mid$(notesText, posB + Len(cTAG_OPEN), posE - (posB + Len(cTAG_OPEN)))

    Dim mailName As String
    mailName = NotesEmail_QuickExtractMailName(inner)

    Dim finalLabel As String
    If mailName <> "" Then
        finalLabel = slideIndex & ". [" & mailName & "]"
    Else
        finalLabel = slideIndex & ". Send"
    End If

    ' Truncate safely to max 32 characters (Unicode friendly)
    If Len(finalLabel) > 32 Then
        finalLabel = Left$(finalLabel, 29) & "..."
    End If

    NotesEmail_GetDynamicLabel = finalLabel
    Exit Function

SafeExit:
    NotesEmail_GetDynamicLabel = fallbackLabel
End Function

' Quick extraction of Mail profile name from inner block text
Private Function NotesEmail_QuickExtractMailName(ByVal innerText As String) As String
    Dim posB As Long, posE As Long
    posB = InStr(1, innerText, cTAG_MAIL_OPEN, vbTextCompare)
    posE = InStr(1, innerText, cTAG_MAIL_CLOSE, vbTextCompare)

    If posB > 0 And posE > posB Then
        Dim s As String
        s = Mid$(innerText, posB + Len(cTAG_MAIL_OPEN), posE - (posB + Len(cTAG_MAIL_OPEN)))
        ' Clean up control characters and whitespaces
        s = Replace(s, vbCrLf, " ")
        s = Replace(s, vbCr, " ")
        s = Replace(s, vbLf, " ")
        s = Replace(s, vbTab, " ")
        s = Replace(s, Chr(11), " ")
        NotesEmail_QuickExtractMailName = Trim$(s)
        Exit Function
    End If

    ' Fallback check for line-based "Mail = ..." or "Name = ..."
    Dim lines() As String
    lines = Split(Replace(Replace(innerText, vbCrLf, vbLf), vbCr, vbLf), vbLf)
    Dim idx As Long, ln As String, p As Long, k As String
    For idx = LBound(lines) To UBound(lines)
        ln = Trim$(lines(idx))
        p = InStr(ln, "=")
        If p > 1 Then
            k = LCase$(Trim$(Left$(ln, p - 1)))
            If k = "mail" Or k = "mailname" Or k = "name" Then
                s = Trim$(Mid$(ln, p + 1))
                s = Replace(s, vbTab, " ")
                s = Replace(s, Chr(11), " ")
                NotesEmail_QuickExtractMailName = Trim$(s)
                Exit Function
            End If
        End If
    Next idx
End Function

'====================================================================
' [Entry point] Called by the ribbon "Send via Notes" buttons.
'====================================================================
Public Sub NotesEmail_ProcessAndSend(Optional ByVal slideIndex As Long = 1)
    Const cRoutine As String = "NotesEmail_ProcessAndSend"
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

    If pres.Slides.Count < slideIndex Then
        PL_MsgBox "Slide " & slideIndex & " does not exist. Please add more slides.", vbExclamation, "Slide Does Not Exist"
        Exit Sub
    End If

    Dim sld As Slide
    Set sld = pres.Slides(slideIndex)

    Dim notesText As String
    notesText = NotesEmail_ReadNotes(sld)

    Dim cfg As PLEmailConfig
    Dim errMsg As String
    Dim status As Long
    status = NotesEmail_Parse(notesText, cfg, errMsg)

    Select Case status
        Case PL_NOTES_NOTFOUND
            Dim def As PLEmailConfig
            def = NotesEmail_DefaultConfig(pres, slideIndex)
            NotesEmail_AppendBlock sld, NotesEmail_BuildBlock(def), slideIndex
            
            ' Invalidate ribbon buttons so new label reflects immediately
            Call RibbonState_InvalidateNotesButtons

            PL_MsgBox "No email configuration was found in the notes of Slide " & slideIndex & "." & vbCrLf & vbCrLf & _
                   "A default " & cTAG_OPEN & " block has been added to the notes of Slide " & slideIndex & "." & vbCrLf & _
                   "Open the Notes pane on Slide " & slideIndex & ", review and edit the values, then click " & _
                   "'Send via Notes' again to send.", vbInformation, "Email Config Added"

        Case PL_NOTES_MALFORMED
            PL_MsgBox "The " & cTAG_OPEN & " block in Slide " & slideIndex & " notes is invalid:" & vbCrLf & vbCrLf & _
                   "- " & errMsg & vbCrLf & vbCrLf & _
                   "Please fix the block in Slide " & slideIndex & " notes and try again.", vbExclamation, "Invalid Email Config"

        Case PL_NOTES_OK
            ' The mail engine needs the sender (From) and the SMTP server and
            ' stops without them. Check here, before the confirmation, so the
            ' dialog never shows recipients that cannot be resolved.
            Dim senderEmail As String
            senderEmail = AutoConfig_GetSenderEmail()
            If Trim$(senderEmail) = "" Or Trim$(Settings_GetSMTPServer()) = "" Then
                PL_MsgBox "Email settings are incomplete." & vbCrLf & _
                       "Please set Email Domain and SMTP Server in Developer > PL Tools Settings.", _
                       vbExclamation, "Email Settings Required"
                Exit Sub
            End If

            ' Resolve the recipients the engine would pick for an empty [TO]
            ' (the sender) and show exactly those.
            Dim effectiveTo As String
            effectiveTo = cfg.ToList
            If effectiveTo = "" Then effectiveTo = senderEmail

            Dim toDisplay As String
            toDisplay = effectiveTo

            Dim ccDisplay As String
            If cfg.CcList = "" Then
                ccDisplay = "(none)"
            Else
                ccDisplay = cfg.CcList
            End If

            ' Expand ranges (e.g. "1-5" / "1~5") into a concrete list of slide
            ' numbers, clamped to the slides that actually exist.
            Dim resolvedSlides As String
            resolvedSlides = PL_ExpandSlideNumbers(cfg.SlideNumbers, pres.Slides.Count)

            If resolvedSlides <> "All" And resolvedSlides = "" Then
                PL_MsgBox "SlideNumbers (" & cfg.SlideNumbers & ") does not match any slide " & _
                       "in this presentation (1-" & pres.Slides.Count & ")." & vbCrLf & _
                       "Please fix the SlideNumbers line in Slide " & slideIndex & " notes and try again.", _
                       vbExclamation, "No Slides Selected"
                Exit Sub
            End If

            Dim slidesDisplay As String
            If resolvedSlides = "All" Then
                slidesDisplay = "All (" & pres.Slides.Count & " slides)"
            Else
                slidesDisplay = Replace(resolvedSlides, ",", ", ")
            End If

            ' PL_MsgBox needs vbCrLf line breaks to render a multi-line body cleanly.
            Dim bodyDisplay As String
            bodyDisplay = Replace(cfg.Body, vbCrLf, vbLf)
            bodyDisplay = Replace(bodyDisplay, vbCr, vbLf)
            bodyDisplay = Replace(bodyDisplay, vbLf, vbCrLf)

            Dim mailNameDisplay As String
            If cfg.MailName <> "" Then
                mailNameDisplay = "Profile: " & cfg.MailName & vbCrLf
            Else
                mailNameDisplay = ""
            End If

            Dim msg As String
            msg = "Email will be sent using the configuration stored in Slide " & slideIndex & " notes:" & vbCrLf & vbCrLf & _
                  mailNameDisplay & _
                  "To: " & toDisplay & vbCrLf & _
                  "Cc: " & ccDisplay & vbCrLf & _
                  "Subject: " & cfg.Subject & vbCrLf & _
                  "Body: " & bodyDisplay & vbCrLf & _
                  "Slides to send: " & slidesDisplay & vbCrLf & _
                  "Draw Outline: " & PL_BoolToStr(cfg.DrawOutline) & vbCrLf & _
                  "Attach PPT: " & PL_BoolToStr(cfg.AttachPPT) & vbCrLf & _
                  "Slide Width: " & CStr(cfg.SlideWidth) & vbCrLf & vbCrLf & _
                  "Send now?"

            If PL_MsgBox(msg, vbQuestion + vbYesNo, "Confirm Send via Notes") = vbYes Then
                ' effectiveTo, not cfg.ToList: the dialog and the engine must
                ' resolve the same recipients. bHighQuality is deliberately left
                ' at its default - Send via Notes always exports PNG, and the
                ' ribbon quality toggle applies to the Send button only.
                Call ppt_MainEngine(cfg.SlideWidth, cfg.DrawOutline, cfg.AttachPPT, _
                                    cfg.Subject, False, cfg.Body, effectiveTo, resolvedSlides, _
                                    sCcList:=cfg.CcList)
                Call RibbonState_InvalidateNotesButtons
            End If
    End Select
    Exit Sub

ErrHandler:
    PL_MsgBox "Error #" & Err.Number & vbCrLf & Err.Description, vbCritical, cRoutine
End Sub

'====================================================================
' [Parse] Returns PL_NOTES_NOTFOUND / _MALFORMED / _OK.
' Supports both tag-based format and legacy Key = Value lines.
'====================================================================
Private Function NotesEmail_Parse(ByVal notesText As String, ByRef cfg As PLEmailConfig, ByRef errMsg As String) As Long
    Dim posB As Long, posE As Long
    posB = InStr(1, notesText, cTAG_OPEN, vbTextCompare)
    posE = InStr(1, notesText, cTAG_CLOSE, vbTextCompare)

    If posB = 0 And posE = 0 Then
        NotesEmail_Parse = PL_NOTES_NOTFOUND
        Exit Function
    End If
    If posB = 0 Then
        errMsg = "Opening tag " & cTAG_OPEN & " is missing."
        NotesEmail_Parse = PL_NOTES_MALFORMED
        Exit Function
    End If
    If posE = 0 Then
        errMsg = "Closing tag " & cTAG_CLOSE & " is missing."
        NotesEmail_Parse = PL_NOTES_MALFORMED
        Exit Function
    End If
    If posE < posB Then
        errMsg = "Closing tag appears before the opening tag."
        NotesEmail_Parse = PL_NOTES_MALFORMED
        Exit Function
    End If

    Dim inner As String
    inner = Mid$(notesText, posB + Len(cTAG_OPEN), posE - (posB + Len(cTAG_OPEN)))

    ' Decide the dialect from the structural text only. A legacy Key = Value
    ' block whose body happens to mention "[TO]" must not be routed to the tag
    ' parser, which would then report a missing Subject that is plainly there.
    Dim probe As String
    probe = inner

    Dim probeBodyOpen As Long, probeBodyClose As Long
    probeBodyOpen = InStr(1, probe, cTAG_BODY_OPEN, vbTextCompare)
    probeBodyClose = InStr(1, probe, cTAG_BODY_CLOSE, vbTextCompare)
    If probeBodyOpen > 0 And probeBodyClose > probeBodyOpen Then
        probe = Left$(probe, probeBodyOpen - 1) & Mid$(probe, probeBodyClose + Len(cTAG_BODY_CLOSE))
    End If

    Dim isTagBased As Boolean
    isTagBased = (InStr(1, probe, cTAG_TO_OPEN, vbTextCompare) > 0) Or _
                 (InStr(1, probe, cTAG_SUBJ_OPEN, vbTextCompare) > 0) Or _
                 (InStr(1, probe, cTAG_MAIL_OPEN, vbTextCompare) > 0) Or _
                 (InStr(1, probe, cTAG_SLIDES_OPEN, vbTextCompare) > 0) Or _
                 (InStr(1, probe, cTAG_SLIDENUMS_OPEN, vbTextCompare) > 0)

    If isTagBased Then
        NotesEmail_Parse = NotesEmail_ParseTagBased(inner, cfg, errMsg)
    Else
        NotesEmail_Parse = NotesEmail_ParseLineBased(inner, cfg, errMsg)
    End If
End Function

'====================================================================
' Tag-based parser
'====================================================================
Private Function NotesEmail_ParseTagBased(ByVal inner As String, ByRef cfg As PLEmailConfig, ByRef errMsg As String) As Long
    Dim c As PLEmailConfig
    c.SlideWidth = 0
    c.SlideNumbers = ""
    Dim hasSubject As Boolean
    Dim hasSlideNumbers As Boolean

    Dim tagContent As String
    Dim b As Boolean
    Dim parsedWidth As Long
    Dim norm As String

    ' 1. [BODY] (Optional) - Extract first so that words inside the body cannot collide with tags
    If NotesEmail_ExtractTag(inner, "BODY", tagContent, errMsg) Then
        c.Body = NotesEmail_TrimOuterBlank(tagContent)
    ElseIf errMsg <> "" Then
        NotesEmail_ParseTagBased = PL_NOTES_MALFORMED
        Exit Function
    End If

    ' 2. [SUBJECT] (Required) - Extracted before the address tags for the same
    '    reason as the body: a subject like "Q3 [CC] rollup" is free text, and
    '    leaving it in place would make step 4 read the [CC] inside it.
    If NotesEmail_ExtractTag(inner, "SUBJECT", tagContent, errMsg) Then
        c.Subject = NotesEmail_CleanSingleLine(tagContent)
        hasSubject = (c.Subject <> "")
    ElseIf errMsg <> "" Then
        NotesEmail_ParseTagBased = PL_NOTES_MALFORMED
        Exit Function
    End If

    ' 3. [MAIL] (Optional)
    If NotesEmail_ExtractTag(inner, "MAIL", tagContent, errMsg) Then
        c.MailName = NotesEmail_CleanSingleLine(tagContent)
    ElseIf errMsg <> "" Then
        NotesEmail_ParseTagBased = PL_NOTES_MALFORMED
        Exit Function
    End If

    ' 4. [TO] (Optional)
    If NotesEmail_ExtractTag(inner, "TO", tagContent, errMsg) Then
        If NotesEmail_CleanSingleLine(tagContent) <> "" Then
            norm = NotesEmail_NormalizeEmailBlock(tagContent)
            If norm = "" Then
                errMsg = "The [TO] block contains an invalid email address."
                NotesEmail_ParseTagBased = PL_NOTES_MALFORMED
                Exit Function
            End If
            c.ToList = norm
        End If
    ElseIf errMsg <> "" Then
        NotesEmail_ParseTagBased = PL_NOTES_MALFORMED
        Exit Function
    End If

    ' 5. [CC] (Optional)
    If NotesEmail_ExtractTag(inner, "CC", tagContent, errMsg) Then
        If NotesEmail_CleanSingleLine(tagContent) <> "" Then
            norm = NotesEmail_NormalizeEmailBlock(tagContent)
            If norm = "" Then
                errMsg = "The [CC] block contains an invalid email address."
                NotesEmail_ParseTagBased = PL_NOTES_MALFORMED
                Exit Function
            End If
            c.CcList = norm
        End If
    ElseIf errMsg <> "" Then
        NotesEmail_ParseTagBased = PL_NOTES_MALFORMED
        Exit Function
    End If

    ' 6. [SLIDES] or [SLIDENUMBERS] (Required)
    Dim hasSlidesTag As Boolean
    If NotesEmail_ExtractTag(inner, "SLIDES", tagContent, errMsg) Then
        hasSlidesTag = True
    ElseIf errMsg <> "" Then
        NotesEmail_ParseTagBased = PL_NOTES_MALFORMED
        Exit Function
    ElseIf NotesEmail_ExtractTag(inner, "SLIDENUMBERS", tagContent, errMsg) Then
        hasSlidesTag = True
    ElseIf errMsg <> "" Then
        NotesEmail_ParseTagBased = PL_NOTES_MALFORMED
        Exit Function
    End If

    If hasSlidesTag Then
        Dim slideVal As String
        slideVal = NotesEmail_CleanSingleLine(tagContent)
        If slideVal = "" Then
            errMsg = "SlideNumbers is required. Use 'All', a range such as '1-5', or a list such as '1,3,5'."
            NotesEmail_ParseTagBased = PL_NOTES_MALFORMED
            Exit Function
        End If
        If Not PL_IsValidSlideNumberList(slideVal) Then
            errMsg = "SlideNumbers must be 'All', a valid range such as '1-5', or a list such as '1,3,5'."
            NotesEmail_ParseTagBased = PL_NOTES_MALFORMED
            Exit Function
        End If
        c.SlideNumbers = slideVal
        hasSlideNumbers = True
    End If

    ' 7. [OUTLINE] or [DRAWOUTLINE] (Optional)
    Dim hasOutlineTag As Boolean
    If NotesEmail_ExtractTag(inner, "OUTLINE", tagContent, errMsg) Then
        hasOutlineTag = True
    ElseIf errMsg <> "" Then
        NotesEmail_ParseTagBased = PL_NOTES_MALFORMED
        Exit Function
    ElseIf NotesEmail_ExtractTag(inner, "DRAWOUTLINE", tagContent, errMsg) Then
        hasOutlineTag = True
    ElseIf errMsg <> "" Then
        NotesEmail_ParseTagBased = PL_NOTES_MALFORMED
        Exit Function
    End If
    If hasOutlineTag Then
        If Not PL_TryParseBool(NotesEmail_CleanSingleLine(tagContent), b) Then
            errMsg = "DrawOutline must be True or False."
            NotesEmail_ParseTagBased = PL_NOTES_MALFORMED
            Exit Function
        End If
        c.DrawOutline = b
    End If

    ' 8. [ATTACH_PPT] or [ATTACHPPT] (Optional)
    Dim hasAttachTag As Boolean
    If NotesEmail_ExtractTag(inner, "ATTACH_PPT", tagContent, errMsg) Then
        hasAttachTag = True
    ElseIf errMsg <> "" Then
        NotesEmail_ParseTagBased = PL_NOTES_MALFORMED
        Exit Function
    ElseIf NotesEmail_ExtractTag(inner, "ATTACHPPT", tagContent, errMsg) Then
        hasAttachTag = True
    ElseIf errMsg <> "" Then
        NotesEmail_ParseTagBased = PL_NOTES_MALFORMED
        Exit Function
    End If
    If hasAttachTag Then
        If Not PL_TryParseBool(NotesEmail_CleanSingleLine(tagContent), b) Then
            errMsg = "AttachPPT must be True or False."
            NotesEmail_ParseTagBased = PL_NOTES_MALFORMED
            Exit Function
        End If
        c.AttachPPT = b
    End If

    ' 9. [WIDTH] or [SLIDEWIDTH] (Optional)
    Dim hasWidthTag As Boolean
    If NotesEmail_ExtractTag(inner, "WIDTH", tagContent, errMsg) Then
        hasWidthTag = True
    ElseIf errMsg <> "" Then
        NotesEmail_ParseTagBased = PL_NOTES_MALFORMED
        Exit Function
    ElseIf NotesEmail_ExtractTag(inner, "SLIDEWIDTH", tagContent, errMsg) Then
        hasWidthTag = True
    ElseIf errMsg <> "" Then
        NotesEmail_ParseTagBased = PL_NOTES_MALFORMED
        Exit Function
    End If
    If hasWidthTag Then
        If Not PL_TryParseLongInRange(NotesEmail_CleanSingleLine(tagContent), PL_MIN_SLIDE_WIDTH, PL_MAX_SLIDE_WIDTH, parsedWidth) Then
            errMsg = "SlideWidth must be a whole number from " & CStr(PL_MIN_SLIDE_WIDTH) & " to " & CStr(PL_MAX_SLIDE_WIDTH) & "."
            NotesEmail_ParseTagBased = PL_NOTES_MALFORMED
            Exit Function
        End If
        c.SlideWidth = parsedWidth
    End If

    ' Check for unknown leftovers or malformed unclosed tags
    Dim leftover As String
    leftover = NotesEmail_CleanSingleLine(inner)
    If leftover <> "" Then
        If InStr(leftover, "=") > 0 Then
            ' A Key = Value line left inside a tag block is silently ignored by
            ' the tag parser, so say so instead of accepting a half-applied config.
            errMsg = "This block uses the tag format, so 'Key = Value' lines are ignored. " & _
                     "Convert this line to a tag: " & leftover
            NotesEmail_ParseTagBased = PL_NOTES_MALFORMED
            Exit Function
        ElseIf InStr(leftover, "[") > 0 Or InStr(leftover, "]") > 0 Then
            errMsg = "Unknown setting or malformed tag found in email block: " & leftover
            NotesEmail_ParseTagBased = PL_NOTES_MALFORMED
            Exit Function
        End If
    End If

    If Not hasSubject Then
        errMsg = "Subject is required and cannot be empty."
        NotesEmail_ParseTagBased = PL_NOTES_MALFORMED
        Exit Function
    End If

    If Not hasSlideNumbers Then
        errMsg = "SlideNumbers is required. Add an explicit [SLIDES] All [/SLIDES] block."
        NotesEmail_ParseTagBased = PL_NOTES_MALFORMED
        Exit Function
    End If

    If c.SlideWidth <= 0 Then c.SlideWidth = 1000

    cfg = c
    NotesEmail_ParseTagBased = PL_NOTES_OK
End Function

'====================================================================
' Line-based parser (Legacy Key = Value fallback)
'====================================================================
Private Function NotesEmail_ParseLineBased(ByVal inner As String, ByRef cfg As PLEmailConfig, ByRef errMsg As String) As Long
    inner = Replace(inner, vbCrLf, vbLf)
    inner = Replace(inner, vbCr, vbLf)

    Dim c As PLEmailConfig
    c.SlideWidth = 0
    c.SlideNumbers = ""
    Dim hasSubject As Boolean
    Dim hasSlideNumbers As Boolean

    ' Extract optional multi-line [BODY] ... [/BODY] region first
    Dim hasBodyTags As Boolean
    Dim bodyFromTags As String
    Dim bo As Long, bc As Long
    bo = InStr(1, inner, cTAG_BODY_OPEN, vbTextCompare)
    bc = InStr(1, inner, cTAG_BODY_CLOSE, vbTextCompare)
    If bo > 0 Or bc > 0 Then
        If bo = 0 Or bc = 0 Or bc < bo Then
            errMsg = "The " & cTAG_BODY_OPEN & " ... " & cTAG_BODY_CLOSE & _
                     " block is malformed (check its opening and closing tags)."
            NotesEmail_ParseLineBased = PL_NOTES_MALFORMED
            Exit Function
        End If
        bodyFromTags = Mid$(inner, bo + Len(cTAG_BODY_OPEN), bc - (bo + Len(cTAG_BODY_OPEN)))
        bodyFromTags = NotesEmail_TrimOuterBlank(bodyFromTags)
        hasBodyTags = True
        inner = Left$(inner, bo - 1) & Mid$(inner, bc + Len(cTAG_BODY_CLOSE))
    End If

    Dim lines() As String
    lines = Split(inner, vbLf)

    Dim idx As Long, ln As String, p As Long, k As String, v As String
    Dim b As Boolean
    Dim norm As String
    Dim parsedWidth As Long
    Dim seenKeys As Object
    Set seenKeys = CreateObject("Scripting.Dictionary")

    For idx = LBound(lines) To UBound(lines)
        ln = Trim$(lines(idx))
        If ln <> "" Then
            p = InStr(ln, "=")
            If p <= 1 Then
                errMsg = "Each setting line must use the form Key = Value. Invalid line: " & ln
                NotesEmail_ParseLineBased = PL_NOTES_MALFORMED
                Exit Function
            End If

            k = LCase$(Trim$(Left$(ln, p - 1)))
            v = Trim$(Mid$(ln, p + 1))

            Select Case k
                Case "mail", "mailname", "name", "to", "cc", "subject", "body", "slidenumbers", "drawoutline", "attachppt", "slidewidth"
                    If seenKeys.Exists(k) Then
                        errMsg = "The '" & k & "' setting appears more than once. Keep only one value."
                        NotesEmail_ParseLineBased = PL_NOTES_MALFORMED
                        Exit Function
                    End If
                    seenKeys.Add k, True

                Case Else
                    errMsg = "Unknown setting '" & k & "'. Check the key name in the PL Tools email block."
                    NotesEmail_ParseLineBased = PL_NOTES_MALFORMED
                    Exit Function
            End Select

            Select Case k
                Case "mail", "mailname", "name"
                    c.MailName = v

                Case "to"
                    If v <> "" Then
                        norm = Settings_NormalizeEmailList(v)
                        If norm = "" Then
                            errMsg = "The 'To' line contains an invalid email address."
                            NotesEmail_ParseLineBased = PL_NOTES_MALFORMED
                            Exit Function
                        End If
                        c.ToList = norm
                    End If

                Case "cc"
                    If v <> "" Then
                        norm = Settings_NormalizeEmailList(v)
                        If norm = "" Then
                            errMsg = "The 'Cc' line contains an invalid email address."
                            NotesEmail_ParseLineBased = PL_NOTES_MALFORMED
                            Exit Function
                        End If
                        c.CcList = norm
                    End If

                Case "subject"
                    c.Subject = v
                    hasSubject = (v <> "")

                Case "body"
                    If hasBodyTags Then
                        errMsg = "Use either Body = ... or a [BODY] ... [/BODY] block, not both."
                        NotesEmail_ParseLineBased = PL_NOTES_MALFORMED
                        Exit Function
                    End If
                    c.Body = v

                Case "slidenumbers"
                    If v = "" Then
                        errMsg = "SlideNumbers is required. Use 'All', a range such as '1-5', or a list such as '1,3,5'."
                        NotesEmail_ParseLineBased = PL_NOTES_MALFORMED
                        Exit Function
                    End If
                    If Not PL_IsValidSlideNumberList(v) Then
                        errMsg = "SlideNumbers must be 'All', a valid range such as '1-5', or a list such as '1,3,5'."
                        NotesEmail_ParseLineBased = PL_NOTES_MALFORMED
                        Exit Function
                    End If
                    c.SlideNumbers = v
                    hasSlideNumbers = True

                Case "drawoutline"
                    If Not PL_TryParseBool(v, b) Then
                        errMsg = "DrawOutline must be True or False."
                        NotesEmail_ParseLineBased = PL_NOTES_MALFORMED
                        Exit Function
                    End If
                    c.DrawOutline = b

                Case "attachppt"
                    If Not PL_TryParseBool(v, b) Then
                        errMsg = "AttachPPT must be True or False."
                        NotesEmail_ParseLineBased = PL_NOTES_MALFORMED
                        Exit Function
                    End If
                    c.AttachPPT = b

                Case "slidewidth"
                    If Not PL_TryParseLongInRange(v, PL_MIN_SLIDE_WIDTH, PL_MAX_SLIDE_WIDTH, parsedWidth) Then
                        errMsg = "SlideWidth must be a whole number from " & CStr(PL_MIN_SLIDE_WIDTH) & _
                                 " to " & CStr(PL_MAX_SLIDE_WIDTH) & "."
                        NotesEmail_ParseLineBased = PL_NOTES_MALFORMED
                        Exit Function
                    End If
                    c.SlideWidth = parsedWidth
            End Select
        End If
    Next idx

    If hasBodyTags Then c.Body = bodyFromTags

    If Not hasSubject Then
        errMsg = "Subject is required and cannot be empty."
        NotesEmail_ParseLineBased = PL_NOTES_MALFORMED
        Exit Function
    End If

    If Not hasSlideNumbers Then
        errMsg = "SlideNumbers is required. Add an explicit SlideNumbers = All (or a specific range/list) line."
        NotesEmail_ParseLineBased = PL_NOTES_MALFORMED
        Exit Function
    End If

    If c.SlideWidth <= 0 Then c.SlideWidth = 1000

    cfg = c
    NotesEmail_ParseLineBased = PL_NOTES_OK
End Function

'====================================================================
' Tag Extraction Helper
'====================================================================
Private Function NotesEmail_ExtractTag(ByRef srcText As String, ByVal tagName As String, _
                                       ByRef extractedText As String, ByRef errMsg As String) As Boolean
    Dim tagOpen As String, tagClose As String
    tagOpen = "[" & tagName & "]"
    tagClose = "[/" & tagName & "]"

    Dim posB As Long, posE As Long
    posB = InStr(1, srcText, tagOpen, vbTextCompare)
    posE = InStr(1, srcText, tagClose, vbTextCompare)

    If posB = 0 And posE = 0 Then
        NotesEmail_ExtractTag = False
        Exit Function
    End If

    If posB = 0 Or posE = 0 Or posE < posB Then
        errMsg = "The " & tagOpen & " ... " & tagClose & " block is malformed (check opening and closing tags)."
        NotesEmail_ExtractTag = False
        Exit Function
    End If

    ' Check for duplicate tag
    Dim nextOpen As Long
    nextOpen = InStr(posB + Len(tagOpen), srcText, tagOpen, vbTextCompare)
    If nextOpen > 0 And nextOpen < posE Then
        errMsg = "The " & tagOpen & " setting appears more than once. Keep only one block."
        NotesEmail_ExtractTag = False
        Exit Function
    End If

    extractedText = Mid$(srcText, posB + Len(tagOpen), posE - (posB + Len(tagOpen)))
    srcText = Left$(srcText, posB - 1) & Mid$(srcText, posE + Len(tagClose))
    NotesEmail_ExtractTag = True
End Function

' Clean single-line values (remove line breaks, tabs, Shift-Enter)
Private Function NotesEmail_CleanSingleLine(ByVal s As String) As String
    s = Replace(s, vbCrLf, " ")
    s = Replace(s, vbCr, " ")
    s = Replace(s, vbLf, " ")
    s = Replace(s, vbTab, " ")
    s = Replace(s, Chr(11), " ")
    NotesEmail_CleanSingleLine = Trim$(s)
End Function

' Normalize multi-line email lists separated by newlines, commas, or semicolons
Private Function NotesEmail_NormalizeEmailBlock(ByVal rawText As String) As String
    Dim s As String
    s = rawText
    s = Replace(s, vbCrLf, ",")
    s = Replace(s, vbCr, ",")
    s = Replace(s, vbLf, ",")
    s = Replace(s, vbTab, ",")
    s = Replace(s, Chr(11), ",")
    s = Replace(s, ";", ",")
    NotesEmail_NormalizeEmailBlock = Settings_NormalizeEmailList(s)
End Function

'====================================================================
' [Build] Default configuration + block text
'====================================================================
Private Function NotesEmail_DefaultConfig(ByVal pres As Presentation, ByVal slideIndex As Long) As PLEmailConfig
    Dim c As PLEmailConfig
    Dim toDefault As String

    toDefault = AutoConfig_GetSenderEmail()

    c.MailName = "Sending Manager"
    c.ToList = toDefault
    c.CcList = ""
    c.Subject = PL_GetDefaultSubject(pres) & " (Sld " & slideIndex & ")"
    c.Body = PL_GetDefaultBody()
    c.SlideNumbers = "All"
    c.DrawOutline = g_bOutline
    c.AttachPPT = g_bAttachPPT
    If g_lWidth > 0 Then
        c.SlideWidth = g_lWidth
    Else
        c.SlideWidth = 1000
    End If

    NotesEmail_DefaultConfig = c
End Function

Private Function NotesEmail_BuildBlock(ByRef cfg As PLEmailConfig) As String
    Dim bodyText As String
    bodyText = Replace(cfg.Body, vbCrLf, vbLf)
    bodyText = Replace(bodyText, vbCr, vbLf)
    bodyText = Replace(bodyText, vbLf, vbCrLf)

    Dim s As String
    s = cTAG_OPEN & vbCrLf
    If cfg.MailName <> "" Then
        s = s & "[Mail]" & cfg.MailName & "[/Mail]" & vbCrLf
    End If
    s = s & "[TO]" & vbCrLf & cfg.ToList & vbCrLf & "[/TO]" & vbCrLf
    If cfg.CcList <> "" Then
        s = s & "[CC]" & vbCrLf & cfg.CcList & vbCrLf & "[/CC]" & vbCrLf
    Else
        s = s & "[CC]" & vbCrLf & "[/CC]" & vbCrLf
    End If
    s = s & "[SUBJECT]" & vbCrLf & cfg.Subject & vbCrLf & "[/SUBJECT]" & vbCrLf
    s = s & "[SLIDES] " & cfg.SlideNumbers & " [/SLIDES]" & vbCrLf
    s = s & "[OUTLINE] " & PL_BoolToStr(cfg.DrawOutline) & " [/OUTLINE]" & vbCrLf
    s = s & "[ATTACH_PPT] " & PL_BoolToStr(cfg.AttachPPT) & " [/ATTACH_PPT]" & vbCrLf
    s = s & "[WIDTH] " & CStr(cfg.SlideWidth) & " [/WIDTH]" & vbCrLf
    s = s & "[BODY]" & vbCrLf
    s = s & bodyText & vbCrLf
    s = s & "[/BODY]" & vbCrLf
    s = s & cTAG_CLOSE
    NotesEmail_BuildBlock = s
End Function

'====================================================================
' [Helper] Strip leading/trailing blank lines and surrounding whitespace
' from a multi-line block, while preserving interior line breaks.
'====================================================================
' vbCr must be in both lists: PowerPoint's TextRange.Text separates paragraphs
' with vbCr, and the tag-based parser feeds this raw notes text (unlike the
' line-based parser, which normalizes vbCr to vbLf before splitting).
Private Function NotesEmail_TrimOuterBlank(ByVal s As String) As String
    Do While Len(s) > 0
        Select Case Left$(s, 1)
            Case vbCr, vbLf, " ", vbTab, Chr(11): s = Mid$(s, 2)
            Case Else: Exit Do
        End Select
    Loop
    Do While Len(s) > 0
        Select Case Right$(s, 1)
            Case vbCr, vbLf, " ", vbTab, Chr(11): s = Left$(s, Len(s) - 1)
            Case Else: Exit Do
        End Select
    Loop
    NotesEmail_TrimOuterBlank = s
End Function

'====================================================================
' [Notes I/O] Read / append text on the notes page of a slide
'====================================================================
' PlaceholderFormat raises on a shape that is not a placeholder. Under a
' procedure-wide On Error Resume Next that error would resume on the NEXT
' statement - which is inside the If body - and hand back a plain text box as
' if it were the notes placeholder. So the type is read into a variable under a
' tightly scoped trap, and only then compared.
Private Function NotesEmail_GetNotesShape(ByVal sld As Slide) As Shape
    Dim shp As Shape
    Dim placeholderType As Long

    On Error Resume Next
    For Each shp In sld.NotesPage.Shapes
        If shp.Type = msoPlaceholder Then
            If shp.HasTextFrame Then
                placeholderType = -1
                placeholderType = shp.PlaceholderFormat.Type
                If placeholderType = ppPlaceholderBody Then
                    Set NotesEmail_GetNotesShape = shp
                    Exit For
                End If
            End If
        End If
    Next shp
    On Error GoTo 0
End Function

Private Function NotesEmail_ReadNotes(ByVal sld As Slide) As String
    Dim shp As Shape
    Set shp = NotesEmail_GetNotesShape(sld)
    If shp Is Nothing Then Exit Function

    On Error Resume Next
    NotesEmail_ReadNotes = shp.TextFrame.TextRange.Text
    On Error GoTo 0
End Function

Private Sub NotesEmail_AppendBlock(ByVal sld As Slide, ByVal blockText As String, ByVal slideIndex As Long)
    Dim shp As Shape
    Set shp = NotesEmail_GetNotesShape(sld)

    If shp Is Nothing Then
        Err.Raise vbObjectError + 620, "NotesEmail_AppendBlock", _
                  "Slide " & slideIndex & " has no notes text placeholder to write to."
    End If

    Dim existing As String
    existing = shp.TextFrame.TextRange.Text

    If Trim$(existing) = "" Then
        shp.TextFrame.TextRange.Text = blockText
    Else
        shp.TextFrame.TextRange.Text = existing & vbCrLf & vbCrLf & blockText
    End If
End Sub
