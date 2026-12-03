Attribute VB_Name = "Mod08_Update"
Option Explicit

Public Const PL_TOOLS_VERSION As String = "1.6.0"

Private Const cUPDATE_OWNER As String = "KwangBeomPark"
Private Const cUPDATE_REPOSITORY As String = "03_vba_PPT_Addin"
Private Const cASSET_PREFIX As String = "PLToolsPPTAddin-v"
Private Const cASSET_EXTENSION As String = ".ppam"
Private Const cAPI_VERSION As String = "2026-03-10"
Private Const cHTTP_RESOLVE_TIMEOUT_MS As Long = 5000
Private Const cHTTP_CONNECT_TIMEOUT_MS As Long = 5000
Private Const cHTTP_SEND_TIMEOUT_MS As Long = 5000
Private Const cHTTP_RECEIVE_TIMEOUT_MS As Long = 20000

' Background daily check. Its state is run-time data, which the enterprise
' registry spec forbids under PL_Suite, so it lives in a per-user local file.
Private Const cSTATE_FILE_NAME As String = "update-check.ini"

Private m_backgroundHttp As Object
Private m_bPollingBackgroundCheck As Boolean
Private m_bUpdateStateLoaded As Boolean
Private m_sKnownLatestVersion As String
Private m_sLastBackgroundCheck As String   ' yyyymmddhhnnss, local time
Private m_bAutoCheckEnabled As Boolean

Private Const cPROV_RSA_AES As Long = 24
Private Const cCRYPT_VERIFYCONTEXT As Long = &HF0000000
Private Const cCALG_SHA_256 As Long = &H800C&
Private Const cHP_HASHVAL As Long = 2

#If VBA7 Then
Private Declare PtrSafe Function CryptAcquireContext Lib "advapi32.dll" Alias "CryptAcquireContextA" ( _
    ByRef phProv As LongPtr, ByVal pszContainer As String, ByVal pszProvider As String, _
    ByVal dwProvType As Long, ByVal dwFlags As Long) As Long
Private Declare PtrSafe Function CryptCreateHash Lib "advapi32.dll" ( _
    ByVal hProv As LongPtr, ByVal Algid As Long, ByVal hKey As LongPtr, _
    ByVal dwFlags As Long, ByRef phHash As LongPtr) As Long
Private Declare PtrSafe Function CryptHashData Lib "advapi32.dll" ( _
    ByVal hHash As LongPtr, ByRef pbData As Any, ByVal dwDataLen As Long, _
    ByVal dwFlags As Long) As Long
Private Declare PtrSafe Function CryptGetHashParam Lib "advapi32.dll" ( _
    ByVal hHash As LongPtr, ByVal dwParam As Long, ByRef pbData As Any, _
    ByRef pdwDataLen As Long, ByVal dwFlags As Long) As Long
Private Declare PtrSafe Function CryptDestroyHash Lib "advapi32.dll" ( _
    ByVal hHash As LongPtr) As Long
Private Declare PtrSafe Function CryptReleaseContext Lib "advapi32.dll" ( _
    ByVal hProv As LongPtr, ByVal dwFlags As Long) As Long
#Else
Private Declare Function CryptAcquireContext Lib "advapi32.dll" Alias "CryptAcquireContextA" ( _
    ByRef phProv As Long, ByVal pszContainer As String, ByVal pszProvider As String, _
    ByVal dwProvType As Long, ByVal dwFlags As Long) As Long
Private Declare Function CryptCreateHash Lib "advapi32.dll" ( _
    ByVal hProv As Long, ByVal Algid As Long, ByVal hKey As Long, _
    ByVal dwFlags As Long, ByRef phHash As Long) As Long
Private Declare Function CryptHashData Lib "advapi32.dll" ( _
    ByVal hHash As Long, ByRef pbData As Any, ByVal dwDataLen As Long, _
    ByVal dwFlags As Long) As Long
Private Declare Function CryptGetHashParam Lib "advapi32.dll" ( _
    ByVal hHash As Long, ByVal dwParam As Long, ByRef pbData As Any, _
    ByRef pdwDataLen As Long, ByVal dwFlags As Long) As Long
Private Declare Function CryptDestroyHash Lib "advapi32.dll" ( _
    ByVal hHash As Long) As Long
Private Declare Function CryptReleaseContext Lib "advapi32.dll" ( _
    ByVal hProv As Long, ByVal dwFlags As Long) As Long
#End If

Public Function Update_GetCurrentVersionLabel() As String
    Update_GetCurrentVersionLabel = "Current Version: v" & PL_TOOLS_VERSION
End Function

Private Function Update_LatestReleaseApiUrl() As String
    Update_LatestReleaseApiUrl = "https://api.github.com/repos/" & cUPDATE_OWNER & "/" & _
                                 cUPDATE_REPOSITORY & "/releases/latest"
End Function

' =====================================================================
' Background daily check (Home-tab update label only - never downloads or prompts)
' =====================================================================

' Starts an asynchronous latest-release request when automatic checks are on
' and no check has run yet today. Returns immediately; the response
' is read by Update_PollBackgroundCheck. Never raises.
Public Sub Update_StartBackgroundCheck(Optional ByVal force As Boolean = False)
    On Error GoTo SafeExit

    Update_LoadState
    If Not m_backgroundHttp Is Nothing Then Exit Sub
    If Not force Then
        If Not m_bAutoCheckEnabled Then Exit Sub
        If Not Update_IsBackgroundCheckDue() Then Exit Sub
    End If

    Dim http As Object
    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
    http.SetTimeouts cHTTP_RESOLVE_TIMEOUT_MS, cHTTP_CONNECT_TIMEOUT_MS, _
                     cHTTP_SEND_TIMEOUT_MS, cHTTP_RECEIVE_TIMEOUT_MS
    http.Open "GET", Update_LatestReleaseApiUrl(), True
    http.SetRequestHeader "Accept", "application/vnd.github+json"
    http.SetRequestHeader "X-GitHub-Api-Version", cAPI_VERSION
    http.SetRequestHeader "User-Agent", "PLToolsPPTAddin-v" & PL_TOOLS_VERSION
    http.Send
    Set m_backgroundHttp = http
    Exit Sub

SafeExit:
    Set m_backgroundHttp = Nothing
End Sub

' Non-blocking: returns True once, when a finished background response has been
' processed. Cheap no-op when no request is in flight, so every ribbon callback
' can call it.
Public Function Update_PollBackgroundCheck() As Boolean
    If m_backgroundHttp Is Nothing Then Exit Function
    If m_bPollingBackgroundCheck Then Exit Function
    m_bPollingBackgroundCheck = True
    On Error GoTo Abandon

    If Not m_backgroundHttp.WaitForResponse(0) Then GoTo CleanExit

    Dim http As Object
    Set http = m_backgroundHttp
    Set m_backgroundHttp = Nothing

    If CLng(http.Status) = 200 Then
        ' A latest release whose tag cannot be used clears the Home-tab update
        ' label rather than leaving an older known version (that Check for
        ' Updates would then reject) on display.
        m_sKnownLatestVersion = Update_GetReleaseTagVersion(CStr(http.ResponseText))
    ElseIf CLng(http.Status) = 404 Then
        ' No published release any more: stop naming a version that a click
        ' would then report as missing. 403/429 keep the known version.
        m_sKnownLatestVersion = ""
    End If

    ' Any HTTP answer, including 403/404, counts as today's check so a
    ' rate-limited network is not queried again on every PowerPoint start.
    m_sLastBackgroundCheck = Format$(Now, "yyyymmddhhnnss")
    Update_SaveState
    Set http = Nothing

    m_bPollingBackgroundCheck = False
    Update_PollBackgroundCheck = True
    RibbonState_InvalidateUpdateBadge
    Exit Function

Abandon:
    ' Offline, proxy block, or timeout: leave the check due for the next start.
    Set m_backgroundHttp = Nothing
CleanExit:
    m_bPollingBackgroundCheck = False
End Function

Public Function Update_IsNewerVersionKnown() As Boolean
    On Error GoTo SafeExit
    Update_LoadState
    If m_sKnownLatestVersion = "" Then Exit Function
    Update_IsNewerVersionKnown = (Update_CompareVersions(PL_TOOLS_VERSION, m_sKnownLatestVersion) < 0)
SafeExit:
End Function

Public Function Update_GetKnownLatestVersion() As String
    Update_LoadState
    Update_GetKnownLatestVersion = m_sKnownLatestVersion
End Function

Public Function Update_GetAutoCheckEnabled() As Boolean
    Update_LoadState
    Update_GetAutoCheckEnabled = m_bAutoCheckEnabled
End Function

Public Sub Update_SetAutoCheckEnabled(ByVal enabled As Boolean)
    Update_LoadState
    m_bAutoCheckEnabled = enabled
    Update_SaveState
End Sub

' Keeps the Home-tab update label consistent with an explicit Check for Updates result.
Private Sub Update_RecordCheckResult(ByVal latestVersion As String)
    Update_LoadState
    m_sKnownLatestVersion = latestVersion
    m_sLastBackgroundCheck = Format$(Now, "yyyymmddhhnnss")
    Update_SaveState
    RibbonState_InvalidateUpdateBadge
End Sub

Private Function Update_IsBackgroundCheckDue() As Boolean
    Dim lastCheck As Date
    If Not Update_TryParseStamp(m_sLastBackgroundCheck, lastCheck) Then
        Update_IsBackgroundCheckDue = True
    ElseIf lastCheck > Now Then
        ' The clock moved backwards; do not suppress checks indefinitely.
        Update_IsBackgroundCheckDue = True
    Else
        ' Calendar day, not a rolling 24 hours: starting PowerPoint a little
        ' earlier than yesterday must still check.
        Update_IsBackgroundCheckDue = (Int(Now) > Int(lastCheck))
    End If
End Function

Private Function Update_TryParseStamp(ByVal stampText As String, ByRef result As Date) As Boolean
    Dim y As Long, mo As Long, d As Long, h As Long, mi As Long, s As Long

    stampText = Trim$(stampText)
    If Len(stampText) <> 14 Then Exit Function
    If Not PL_TryParseLongInRange(Mid$(stampText, 1, 4), 2000, 9999, y) Then Exit Function
    If Not PL_TryParseLongInRange(Mid$(stampText, 5, 2), 1, 12, mo) Then Exit Function
    If Not PL_TryParseLongInRange(Mid$(stampText, 7, 2), 1, 31, d) Then Exit Function
    If Not PL_TryParseLongInRange(Mid$(stampText, 9, 2), 0, 23, h) Then Exit Function
    If Not PL_TryParseLongInRange(Mid$(stampText, 11, 2), 0, 59, mi) Then Exit Function
    If Not PL_TryParseLongInRange(Mid$(stampText, 13, 2), 0, 59, s) Then Exit Function

    On Error GoTo SafeExit
    result = DateSerial(y, mo, d) + TimeSerial(h, mi, s)
    Update_TryParseStamp = True
SafeExit:
End Function

Private Function Update_StateFilePath() As String
    Dim localAppData As String
    localAppData = Trim$(Environ$("LOCALAPPDATA"))
    If localAppData = "" Then Exit Function
    Update_StateFilePath = localAppData & "\PLToolsPPTAddin\" & cSTATE_FILE_NAME
End Function

' FileSystemObject rather than VBA Open, which cannot open paths containing
' characters outside the ANSI code page (for example a Korean user name on a
' non-Korean Windows locale).
Private Sub Update_LoadState()
    If m_bUpdateStateLoaded Then Exit Sub
    m_bUpdateStateLoaded = True
    m_bAutoCheckEnabled = True

    On Error GoTo SafeExit
    Dim statePath As String
    statePath = Update_StateFilePath()
    If statePath = "" Then Exit Sub

    Dim objFSO As Object
    Set objFSO = CreateObject("Scripting.FileSystemObject")
    If Not objFSO.FileExists(statePath) Then Exit Sub

    Dim stream As Object
    Dim lineText As String
    Dim separatorPos As Long
    Dim parsedBool As Boolean
    Set stream = objFSO.OpenTextFile(statePath, 1, False, 0)
    Do While Not stream.AtEndOfStream
        lineText = stream.ReadLine
        separatorPos = InStr(lineText, "=")
        If separatorPos > 1 Then
            Select Case LCase$(Trim$(Left$(lineText, separatorPos - 1)))
                Case "lastcheck"
                    m_sLastBackgroundCheck = Trim$(Mid$(lineText, separatorPos + 1))
                Case "latestversion"
                    m_sKnownLatestVersion = Update_NormalizeVersion(Mid$(lineText, separatorPos + 1))
                Case "autocheck"
                    If PL_TryParseBool(Mid$(lineText, separatorPos + 1), parsedBool) Then
                        m_bAutoCheckEnabled = parsedBool
                    End If
            End Select
        End If
    Loop
    stream.Close

SafeExit:
End Sub

Private Sub Update_SaveState()
    On Error GoTo SafeExit
    Dim statePath As String
    statePath = Update_StateFilePath()
    If statePath = "" Then Exit Sub

    Dim objFSO As Object
    Set objFSO = CreateObject("Scripting.FileSystemObject")
    Update_EnsureFolder objFSO, objFSO.GetParentFolderName(statePath)

    Dim stream As Object
    Set stream = objFSO.CreateTextFile(statePath, True, False)
    stream.WriteLine "LastCheck=" & m_sLastBackgroundCheck
    stream.WriteLine "LatestVersion=" & m_sKnownLatestVersion
    stream.WriteLine "AutoCheck=" & PL_BoolToStr(m_bAutoCheckEnabled)
    stream.Close

SafeExit:
End Sub

Public Sub Update_CheckForLatestRelease()
    Const cRoutine As String = "Update_CheckForLatestRelease"
    On Error GoTo ErrHandler

    Dim apiUrl As String
    Dim releasePageUrl As String
    apiUrl = Update_LatestReleaseApiUrl()
    releasePageUrl = "https://github.com/" & cUPDATE_OWNER & "/" & _
                     cUPDATE_REPOSITORY & "/releases"

    Dim http As Object
    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
    http.SetTimeouts cHTTP_RESOLVE_TIMEOUT_MS, cHTTP_CONNECT_TIMEOUT_MS, _
                     cHTTP_SEND_TIMEOUT_MS, cHTTP_RECEIVE_TIMEOUT_MS
    http.Open "GET", apiUrl, False
    http.SetRequestHeader "Accept", "application/vnd.github+json"
    http.SetRequestHeader "X-GitHub-Api-Version", cAPI_VERSION
    http.SetRequestHeader "User-Agent", "PLToolsPPTAddin-v" & PL_TOOLS_VERSION
    http.Send

    Select Case CLng(http.Status)
        Case 200
            ' Continue below.
        Case 404
            Call Update_RecordCheckResult("")
            PL_MsgBox "No published update release is available yet." & vbCrLf & vbCrLf & _
                   "Update channel:" & vbCrLf & releasePageUrl, _
                   vbInformation, "PL Tools Update"
            GoTo CleanExit
        Case 403, 429
            PL_MsgBox "GitHub temporarily refused the update check (rate limit or access policy)." & vbCrLf & _
                   "Please try again later.", vbExclamation, "PL Tools Update"
            GoTo CleanExit
        Case Else
            PL_MsgBox "Could not check for updates." & vbCrLf & _
                   "GitHub returned HTTP " & CStr(http.Status) & ".", _
                   vbExclamation, "PL Tools Update"
            GoTo CleanExit
    End Select

    Dim responseJson As String
    responseJson = CStr(http.ResponseText)

    Dim latestVersion As String
    latestVersion = Update_GetReleaseTagVersion(responseJson)
    ' Record even an unusable tag (as "") so the Home-tab label matches this result.
    Call Update_RecordCheckResult(latestVersion)
    If latestVersion = "" Then
        Err.Raise vbObjectError + 811, cRoutine, _
                  "The latest release has no tag_name of the form vMAJOR.MINOR.PATCH."
    End If

    Dim versionComparison As Long
    versionComparison = Update_CompareVersions(PL_TOOLS_VERSION, latestVersion)

    If versionComparison = 0 Then
        PL_MsgBox "PL Tools is up to date." & vbCrLf & vbCrLf & _
               "Installed: v" & PL_TOOLS_VERSION & vbCrLf & _
               "Latest: v" & latestVersion, vbInformation, "PL Tools Update"
        GoTo CleanExit
    ElseIf versionComparison > 0 Then
        PL_MsgBox "This installation is newer than the latest published release." & vbCrLf & vbCrLf & _
               "Installed: v" & PL_TOOLS_VERSION & vbCrLf & _
               "Published: v" & latestVersion, vbInformation, "PL Tools Update"
        GoTo CleanExit
    End If

    Dim assetName As String
    Dim downloadUrl As String
    Dim expectedDigest As String
    Dim expectedSize As Long
    assetName = cASSET_PREFIX & latestVersion & cASSET_EXTENSION

    If Not Update_FindReleaseAsset(responseJson, assetName, downloadUrl, _
                                   expectedSize, expectedDigest) Then
        PL_MsgBox "Release v" & latestVersion & " does not contain the expected add-in file:" & _
               vbCrLf & assetName & vbCrLf & vbCrLf & _
               "No file was downloaded.", vbExclamation, "PL Tools Update"
        GoTo CleanExit
    End If

    If Not Update_IsExpectedAssetUrl(downloadUrl, latestVersion, assetName) Then
        Err.Raise vbObjectError + 812, cRoutine, _
                  "The release asset URL did not match the trusted update channel."
    End If
    If expectedSize <= 0 Then
        Err.Raise vbObjectError + 813, cRoutine, "The release asset size is invalid."
    End If
    If Not Update_IsValidSha256Digest(expectedDigest) Then
        Err.Raise vbObjectError + 814, cRoutine, _
                  "The release asset has no valid SHA-256 digest."
    End If

    Dim prompt As String
    prompt = "A newer PL Tools version is available." & vbCrLf & vbCrLf & _
             "Installed: v" & PL_TOOLS_VERSION & vbCrLf & _
             "Latest: v" & latestVersion & vbCrLf & _
             "File: " & assetName & vbCrLf & vbCrLf & _
             "Download and verify it now?" & vbCrLf & _
             "The current add-in will not be replaced or executed automatically."

    If PL_MsgBox(prompt, vbQuestion + vbYesNo, "PL Tools Update") <> vbYes Then
        GoTo CleanExit
    End If

    Dim downloadedPath As String
    downloadedPath = Update_DownloadAndVerify(downloadUrl, latestVersion, assetName, _
                                              expectedSize, expectedDigest)
    If downloadedPath = "" Then GoTo CleanExit

    PL_MsgBox "The update was downloaded and verified." & vbCrLf & vbCrLf & _
           downloadedPath & vbCrLf & vbCrLf & _
           "Close PowerPoint before replacing the installed add-in.", _
           vbInformation, "PL Tools Update"
    Shell "explorer.exe /select,""" & downloadedPath & """", vbNormalFocus

CleanExit:
    Set http = Nothing
    Exit Sub

ErrHandler:
    PL_MsgBox "Could not complete the update check." & vbCrLf & vbCrLf & _
           "Error #" & CStr(Err.Number) & vbCrLf & Err.Description, _
           vbExclamation, "PL Tools Update"
    Resume CleanExit
End Sub

Private Function Update_DownloadAndVerify(ByVal downloadUrl As String, _
                                          ByVal releaseVersion As String, _
                                          ByVal assetName As String, _
                                          ByVal expectedSize As Long, _
                                          ByVal expectedDigest As String) As String
    Const cRoutine As String = "Update_DownloadAndVerify"
    On Error GoTo ErrHandler

    Dim localAppData As String
    localAppData = Trim$(Environ$("LOCALAPPDATA"))
    If localAppData = "" Then
        Err.Raise vbObjectError + 820, cRoutine, "LOCALAPPDATA is not available."
    End If

    Dim rootFolder As String
    Dim updateFolder As String
    rootFolder = localAppData & "\PLToolsPPTAddin\Updates"
    updateFolder = rootFolder & "\v" & releaseVersion

    Dim objFSO As Object
    Set objFSO = CreateObject("Scripting.FileSystemObject")
    Update_EnsureFolder objFSO, localAppData & "\PLToolsPPTAddin"
    Update_EnsureFolder objFSO, rootFolder
    Update_EnsureFolder objFSO, updateFolder

    Dim destinationPath As String
    Dim temporaryPath As String
    destinationPath = updateFolder & "\" & assetName
    temporaryPath = destinationPath & ".download"

    If objFSO.FileExists(temporaryPath) Then objFSO.DeleteFile temporaryPath, True

    Dim http As Object
    Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
    http.SetTimeouts cHTTP_RESOLVE_TIMEOUT_MS, cHTTP_CONNECT_TIMEOUT_MS, _
                     cHTTP_SEND_TIMEOUT_MS, cHTTP_RECEIVE_TIMEOUT_MS
    http.Option(6) = True ' WinHttpRequestOption_EnableRedirects
    http.Open "GET", downloadUrl, False
    http.SetRequestHeader "Accept", "application/octet-stream"
    http.SetRequestHeader "User-Agent", "PLToolsPPTAddin-v" & PL_TOOLS_VERSION
    http.Send

    If CLng(http.Status) <> 200 Then
        Err.Raise vbObjectError + 821, cRoutine, _
                  "The download returned HTTP " & CStr(http.Status) & "."
    End If

    Dim finalUrl As String
    On Error Resume Next
    finalUrl = CStr(http.Option(1)) ' WinHttpRequestOption_URL
    On Error GoTo ErrHandler
    ' An unreadable final URL is a failure, not a pass: otherwise a redirect to
    ' any host would skip the allowed-host check.
    If finalUrl = "" Then
        Err.Raise vbObjectError + 827, cRoutine, _
                  "Windows did not report where the download came from."
    End If
    If Not Update_IsAllowedFinalDownloadUrl(finalUrl, downloadUrl) Then
        Err.Raise vbObjectError + 822, cRoutine, _
                  "The download redirected to an untrusted host."
    End If

    Dim stream As Object
    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 1 ' adTypeBinary
    stream.Open
    stream.Write http.ResponseBody
    stream.SaveToFile temporaryPath, 2 ' adSaveCreateOverWrite
    stream.Close
    Set stream = Nothing

    If Not objFSO.FileExists(temporaryPath) Then
        Err.Raise vbObjectError + 823, cRoutine, "The downloaded file was not created."
    End If
    If objFSO.GetFile(temporaryPath).Size <> expectedSize Then
        Err.Raise vbObjectError + 824, cRoutine, _
                  "The downloaded file size does not match the release metadata."
    End If

    Dim actualDigest As String
    actualDigest = Update_FileSha256(temporaryPath)
    If actualDigest = "" Then
        Err.Raise vbObjectError + 825, cRoutine, _
                  "Windows could not calculate the downloaded file's SHA-256 digest."
    End If
    If StrComp("sha256:" & actualDigest, LCase$(expectedDigest), vbBinaryCompare) <> 0 Then
        Err.Raise vbObjectError + 826, cRoutine, _
                  "The downloaded file failed SHA-256 verification."
    End If

    If objFSO.FileExists(destinationPath) Then objFSO.DeleteFile destinationPath, True
    objFSO.MoveFile temporaryPath, destinationPath
    Update_DownloadAndVerify = destinationPath

CleanExit:
    On Error Resume Next
    If Not stream Is Nothing Then stream.Close
    Set stream = Nothing
    Set http = Nothing
    Set objFSO = Nothing
    On Error GoTo 0
    Exit Function

ErrHandler:
    Dim errorMessage As String
    errorMessage = Err.Description

    On Error Resume Next
    If Not stream Is Nothing Then stream.Close
    If Not objFSO Is Nothing Then
        If temporaryPath <> "" Then
            If objFSO.FileExists(temporaryPath) Then objFSO.DeleteFile temporaryPath, True
        End If
    End If
    On Error GoTo 0

    PL_MsgBox "The update was not saved." & vbCrLf & vbCrLf & errorMessage, _
           vbExclamation, "PL Tools Update"
    Resume CleanExit
End Function

Private Sub Update_EnsureFolder(ByVal objFSO As Object, ByVal folderPath As String)
    If Not objFSO.FolderExists(folderPath) Then objFSO.CreateFolder folderPath
End Sub

Private Function Update_NormalizeVersion(ByVal versionText As String) As String
    Dim normalized As String
    normalized = Trim$(versionText)
    If Len(normalized) > 0 Then
        If Left$(normalized, 1) = "v" Or Left$(normalized, 1) = "V" Then
            normalized = Mid$(normalized, 2)
        End If
    End If

    Dim majorVersion As Long
    Dim minorVersion As Long
    Dim patchVersion As Long
    If Update_TryParseVersion(normalized, majorVersion, minorVersion, patchVersion) Then
        Update_NormalizeVersion = CStr(majorVersion) & "." & _
                                  CStr(minorVersion) & "." & CStr(patchVersion)
    End If
End Function

' A release tag counts only in its exact published form "vMAJOR.MINOR.PATCH"
' (lower-case v, no spaces or leading zeros), because the asset URL is rebuilt
' as "v" & version: "V1.5.7" or "v01.5.7" would pass the version check and
' then fail the URL check. Returns the version without the "v", or "".
Private Function Update_NormalizeReleaseTag(ByVal tagText As String) As String
    If Left$(tagText, 1) <> "v" Then Exit Function

    Dim normalized As String
    normalized = Update_NormalizeVersion(Mid$(tagText, 2))
    If normalized = "" Then Exit Function
    If StrComp("v" & normalized, tagText, vbBinaryCompare) = 0 Then
        Update_NormalizeReleaseTag = normalized
    End If
End Function

' Version from the top-level tag_name of a latest-release response, or "".
Private Function Update_GetReleaseTagVersion(ByVal jsonText As String) As String
    Dim releaseStart As Long
    Dim latestTag As String
    releaseStart = Update_JsonRootObjectStart(jsonText)
    If releaseStart = 0 Then Exit Function
    If Not Update_JsonTopLevelString(jsonText, releaseStart, "tag_name", latestTag) Then Exit Function
    Update_GetReleaseTagVersion = Update_NormalizeReleaseTag(latestTag)
End Function

Private Function Update_CompareVersions(ByVal leftVersion As String, _
                                        ByVal rightVersion As String) As Long
    Dim leftMajor As Long, leftMinor As Long, leftPatch As Long
    Dim rightMajor As Long, rightMinor As Long, rightPatch As Long

    If Not Update_TryParseVersion(leftVersion, leftMajor, leftMinor, leftPatch) Then
        Err.Raise vbObjectError + 830, "Update_CompareVersions", _
                  "The installed version is invalid."
    End If
    If Not Update_TryParseVersion(rightVersion, rightMajor, rightMinor, rightPatch) Then
        Err.Raise vbObjectError + 831, "Update_CompareVersions", _
                  "The release version is invalid."
    End If

    If leftMajor <> rightMajor Then
        Update_CompareVersions = Sgn(leftMajor - rightMajor)
    ElseIf leftMinor <> rightMinor Then
        Update_CompareVersions = Sgn(leftMinor - rightMinor)
    Else
        Update_CompareVersions = Sgn(leftPatch - rightPatch)
    End If
End Function

Private Function Update_TryParseVersion(ByVal versionText As String, _
                                        ByRef majorVersion As Long, _
                                        ByRef minorVersion As Long, _
                                        ByRef patchVersion As Long) As Boolean
    Dim parts() As String
    parts = Split(Trim$(versionText), ".")
    If UBound(parts) - LBound(parts) <> 2 Then Exit Function

    If Not Update_TryParseVersionPart(parts(LBound(parts)), majorVersion) Then Exit Function
    If Not Update_TryParseVersionPart(parts(LBound(parts) + 1), minorVersion) Then Exit Function
    If Not Update_TryParseVersionPart(parts(LBound(parts) + 2), patchVersion) Then Exit Function

    Update_TryParseVersion = True
End Function

Private Function Update_TryParseVersionPart(ByVal partText As String, _
                                            ByRef partValue As Long) As Boolean
    partText = Trim$(partText)
    If partText = "" Then Exit Function
    If Len(partText) > 9 Then Exit Function
    If partText Like "*[!0-9]*" Then Exit Function

    On Error GoTo SafeExit
    partValue = CLng(partText)
    If partValue < 0 Then Exit Function
    Update_TryParseVersionPart = True

SafeExit:
End Function

Private Function Update_FindReleaseAsset(ByVal jsonText As String, _
                                         ByVal expectedName As String, _
                                         ByRef downloadUrl As String, _
                                         ByRef assetSize As Long, _
                                         ByRef digest As String) As Boolean
    ' Every field is read from the matching asset object itself, at its top
    ' level, so key order, other assets and nested objects (uploader) cannot
    ' supply another asset's URL, size or digest.
    Dim releaseStart As Long
    Dim assetsPosition As Long
    releaseStart = Update_JsonRootObjectStart(jsonText)
    If releaseStart = 0 Then Exit Function
    If Not Update_JsonTopLevelValue(jsonText, releaseStart, "assets", assetsPosition) Then Exit Function
    If Mid$(jsonText, assetsPosition, 1) <> "[" Then Exit Function

    Dim cursor As Long
    Dim assetStart As Long
    Dim assetEnd As Long
    Dim assetName As String
    cursor = assetsPosition + 1

    Do
        Update_JsonSkipWhitespace jsonText, cursor
        If Mid$(jsonText, cursor, 1) <> "{" Then Exit Function ' "]" (no match) or malformed
        assetStart = cursor
        assetEnd = Update_JsonContainerEnd(jsonText, assetStart)
        If assetEnd = 0 Then Exit Function

        If Update_JsonTopLevelString(jsonText, assetStart, "name", assetName) Then
            If StrComp(assetName, expectedName, vbBinaryCompare) = 0 Then
                If Not Update_JsonTopLevelString(jsonText, assetStart, "browser_download_url", downloadUrl) Then Exit Function
                If Not Update_JsonTopLevelLong(jsonText, assetStart, "size", assetSize) Then Exit Function
                If Not Update_JsonTopLevelString(jsonText, assetStart, "digest", digest) Then Exit Function
                Update_FindReleaseAsset = True
                Exit Function
            End If
        End If

        cursor = assetEnd + 1
        Update_JsonSkipWhitespace jsonText, cursor
        If Mid$(jsonText, cursor, 1) <> "," Then Exit Function
        cursor = cursor + 1
    Loop
End Function

Private Function Update_IsExpectedAssetUrl(ByVal downloadUrl As String, _
                                           ByVal releaseVersion As String, _
                                           ByVal assetName As String) As Boolean
    Dim expectedUrl As String
    expectedUrl = "https://github.com/" & cUPDATE_OWNER & "/" & cUPDATE_REPOSITORY & _
                  "/releases/download/v" & releaseVersion & "/" & assetName
    Update_IsExpectedAssetUrl = (StrComp(downloadUrl, expectedUrl, vbBinaryCompare) = 0)
End Function

Private Function Update_IsAllowedFinalDownloadUrl(ByVal finalUrl As String, _
                                                  ByVal requestedUrl As String) As Boolean
    Dim lowerUrl As String
    lowerUrl = LCase$(Trim$(finalUrl))

    If StrComp(finalUrl, requestedUrl, vbBinaryCompare) = 0 Then
        Update_IsAllowedFinalDownloadUrl = True
    ElseIf Left$(lowerUrl, Len("https://release-assets.githubusercontent.com/")) = _
           "https://release-assets.githubusercontent.com/" Then
        Update_IsAllowedFinalDownloadUrl = True
    ElseIf Left$(lowerUrl, Len("https://objects.githubusercontent.com/")) = _
           "https://objects.githubusercontent.com/" Then
        Update_IsAllowedFinalDownloadUrl = True
    End If
End Function

Private Function Update_IsValidSha256Digest(ByVal digest As String) As Boolean
    digest = LCase$(Trim$(digest))
    If Left$(digest, 7) <> "sha256:" Then Exit Function

    Dim hexValue As String
    hexValue = Mid$(digest, 8)
    If Len(hexValue) <> 64 Then Exit Function
    If hexValue Like "*[!0-9a-f]*" Then Exit Function

    Update_IsValidSha256Digest = True
End Function

' Position of the "{" that opens the document, or 0 if it is not an object.
Private Function Update_JsonRootObjectStart(ByVal jsonText As String) As Long
    Dim cursor As Long
    cursor = 1
    Update_JsonSkipWhitespace jsonText, cursor
    If Mid$(jsonText, cursor, 1) = "{" Then Update_JsonRootObjectStart = cursor
End Function

' Position just after the closing quote of the string starting at
' quotePosition, or 0 if it is not terminated.
Private Function Update_JsonStringEnd(ByVal jsonText As String, ByVal quotePosition As Long) As Long
    Dim cursor As Long
    Dim currentChar As String
    cursor = quotePosition + 1
    Do While cursor <= Len(jsonText)
        currentChar = Mid$(jsonText, cursor, 1)
        If currentChar = "\" Then
            cursor = cursor + 2
        ElseIf currentChar = Chr$(34) Then
            Update_JsonStringEnd = cursor + 1
            Exit Function
        Else
            cursor = cursor + 1
        End If
    Loop
End Function

' Position of the "}" or "]" that closes the object or array opened at
' openPosition, or 0 if it is not closed or a bracket closes the wrong kind.
Private Function Update_JsonContainerEnd(ByVal jsonText As String, ByVal openPosition As Long) As Long
    Dim cursor As Long
    Dim openers As String
    Dim currentChar As String
    cursor = openPosition
    Do While cursor <= Len(jsonText)
        currentChar = Mid$(jsonText, cursor, 1)
        If currentChar = Chr$(34) Then
            cursor = Update_JsonStringEnd(jsonText, cursor)
            If cursor = 0 Then Exit Function
        Else
            If currentChar = "{" Or currentChar = "[" Then
                openers = openers & currentChar
            ElseIf currentChar = "}" Or currentChar = "]" Then
                If Len(openers) = 0 Then Exit Function
                If (currentChar = "}") <> (Right$(openers, 1) = "{") Then Exit Function
                openers = Left$(openers, Len(openers) - 1)
                If Len(openers) = 0 Then
                    Update_JsonContainerEnd = cursor
                    Exit Function
                End If
            End If
            cursor = cursor + 1
        End If
    Loop
End Function

' Finds keyName among the direct members of the object opened at objectStart
' (keys of nested objects and string values never match; keys are compared
' after decoding escapes) and returns the position of its value.
Private Function Update_JsonTopLevelValue(ByVal jsonText As String, ByVal objectStart As Long, _
                                         ByVal keyName As String, ByRef valuePosition As Long) As Boolean
    Dim objectEnd As Long
    objectEnd = Update_JsonContainerEnd(jsonText, objectStart)
    If objectEnd = 0 Then Exit Function

    Dim cursor As Long
    Dim depth As Long
    Dim expectKey As Boolean
    Dim valueSeen As Boolean
    Dim stringEnd As Long
    Dim afterString As Long
    Dim memberName As String
    Dim memberNameEnd As Long
    Dim currentChar As String
    cursor = objectStart + 1
    expectKey = True
    Do While cursor < objectEnd
        currentChar = Mid$(jsonText, cursor, 1)
        If currentChar = Chr$(34) Then
            stringEnd = Update_JsonStringEnd(jsonText, cursor)
            If stringEnd = 0 Then Exit Function
            If depth = 0 And expectKey Then
                ' A member name: it must be followed by ":".
                afterString = stringEnd
                Update_JsonSkipWhitespace jsonText, afterString
                If Mid$(jsonText, afterString, 1) <> ":" Then Exit Function
                If Not Update_JsonReadString(jsonText, cursor, memberName, memberNameEnd) Then Exit Function
                afterString = afterString + 1
                Update_JsonSkipWhitespace jsonText, afterString
                If StrComp(memberName, keyName, vbBinaryCompare) = 0 Then
                    valuePosition = afterString
                    Update_JsonTopLevelValue = True
                    Exit Function
                End If
                expectKey = False
                valueSeen = False
                cursor = afterString
            Else
                If depth = 0 Then valueSeen = True
                cursor = stringEnd
            End If
        Else
            If currentChar = "{" Or currentChar = "[" Then
                If depth = 0 Then valueSeen = True
                depth = depth + 1
            ElseIf currentChar = "}" Or currentChar = "]" Then
                depth = depth - 1
            ElseIf currentChar = "," And depth = 0 Then
                ' "," ends a member only after its value: {"body":,"tag_name":...} is rejected.
                If expectKey Or Not valueSeen Then Exit Function
                expectKey = True
            ElseIf depth = 0 And currentChar <> " " And currentChar <> vbTab And _
                   currentChar <> vbCr And currentChar <> vbLf Then
                valueSeen = True
            End If
            cursor = cursor + 1
        End If
    Loop
End Function

Private Function Update_JsonTopLevelString(ByVal jsonText As String, ByVal objectStart As Long, _
                                          ByVal keyName As String, ByRef result As String) As Boolean
    Dim valuePosition As Long
    Dim endPosition As Long
    If Not Update_JsonTopLevelValue(jsonText, objectStart, keyName, valuePosition) Then Exit Function
    If Mid$(jsonText, valuePosition, 1) <> Chr$(34) Then Exit Function
    Update_JsonTopLevelString = Update_JsonReadString(jsonText, valuePosition, result, endPosition)
End Function

' Reads a member that is a whole JSON integer (no sign, fraction, exponent
' or leading zero) and fits in a Long.
Private Function Update_JsonTopLevelLong(ByVal jsonText As String, ByVal objectStart As Long, _
                                        ByVal keyName As String, ByRef result As Long) As Boolean
    Dim valuePosition As Long
    If Not Update_JsonTopLevelValue(jsonText, objectStart, keyName, valuePosition) Then Exit Function

    Dim cursor As Long
    Dim digitText As String
    Dim nextChar As String
    cursor = valuePosition
    Do While cursor <= Len(jsonText)
        If Mid$(jsonText, cursor, 1) < "0" Or Mid$(jsonText, cursor, 1) > "9" Then Exit Do
        cursor = cursor + 1
    Loop
    If cursor = valuePosition Or cursor - valuePosition > 10 Then Exit Function
    ' The number must end the member: only whitespace, then "," or "}".
    Dim afterNumber As Long
    afterNumber = cursor
    Update_JsonSkipWhitespace jsonText, afterNumber
    nextChar = Mid$(jsonText, afterNumber, 1)
    If nextChar <> "," And nextChar <> "}" Then Exit Function
    digitText = Mid$(jsonText, valuePosition, cursor - valuePosition)
    If Len(digitText) > 1 And Left$(digitText, 1) = "0" Then Exit Function
    If CDbl(digitText) > 2147483647 Then Exit Function

    result = CLng(digitText)
    Update_JsonTopLevelLong = True
End Function

Private Function Update_JsonReadString(ByVal jsonText As String, ByVal quotePosition As Long, _
                                       ByRef result As String, ByRef endPosition As Long) As Boolean
    Dim cursor As Long
    Dim currentChar As String
    Dim escapedChar As String
    Dim unicodeHex As String
    Dim unicodeValue As Long
    Dim output As String
    cursor = quotePosition + 1

    Do While cursor <= Len(jsonText)
        currentChar = Mid$(jsonText, cursor, 1)
        If currentChar = Chr$(34) Then
            result = output
            endPosition = cursor + 1
            Update_JsonReadString = True
            Exit Function
        ElseIf currentChar = "\" Then
            cursor = cursor + 1
            If cursor > Len(jsonText) Then Exit Function
            escapedChar = Mid$(jsonText, cursor, 1)
            Select Case escapedChar
                Case Chr$(34), "\", "/": output = output & escapedChar
                Case "b": output = output & Chr$(8)
                Case "f": output = output & Chr$(12)
                Case "n": output = output & vbLf
                Case "r": output = output & vbCr
                Case "t": output = output & vbTab
                Case "u"
                    If cursor + 4 > Len(jsonText) Then Exit Function
                    unicodeHex = Mid$(jsonText, cursor + 1, 4)
                    If unicodeHex Like "*[!0-9A-Fa-f]*" Then Exit Function
                    unicodeValue = CLng("&H" & unicodeHex)
                    If unicodeValue > 32767 Then
                        output = output & ChrW$(unicodeValue - 65536)
                    Else
                        output = output & ChrW$(unicodeValue)
                    End If
                    cursor = cursor + 4
                Case Else
                    Exit Function
            End Select
        Else
            output = output & currentChar
        End If
        cursor = cursor + 1
    Loop
End Function

Private Sub Update_JsonSkipWhitespace(ByVal jsonText As String, ByRef cursor As Long)
    Dim currentChar As String
    Do While cursor <= Len(jsonText)
        currentChar = Mid$(jsonText, cursor, 1)
        If currentChar <> " " And currentChar <> vbTab And _
           currentChar <> vbCr And currentChar <> vbLf Then Exit Do
        cursor = cursor + 1
    Loop
End Sub

Private Function Update_FileSha256(ByVal filePath As String) As String
    Const cBUFFER_SIZE As Long = 65536

#If VBA7 Then
    Dim providerHandle As LongPtr
    Dim hashHandle As LongPtr
#Else
    Dim providerHandle As Long
    Dim hashHandle As Long
#End If

    Dim fileNumber As Integer
    Dim fileSize As Long
    Dim remainingBytes As Long
    Dim bytesToRead As Long
    Dim buffer() As Byte
    Dim hashBytes(0 To 31) As Byte
    Dim hashLength As Long
    Dim i As Long

    On Error GoTo CleanExit
    If CryptAcquireContext(providerHandle, vbNullString, vbNullString, _
                           cPROV_RSA_AES, cCRYPT_VERIFYCONTEXT) = 0 Then Exit Function
    If CryptCreateHash(providerHandle, cCALG_SHA_256, 0, 0, hashHandle) = 0 Then GoTo CleanExit

    fileSize = FileLen(filePath)
    remainingBytes = fileSize
    fileNumber = FreeFile
    Open filePath For Binary Access Read As #fileNumber

    Do While remainingBytes > 0
        bytesToRead = cBUFFER_SIZE
        If remainingBytes < bytesToRead Then bytesToRead = remainingBytes
        ReDim buffer(0 To bytesToRead - 1)
        Get #fileNumber, , buffer
        If CryptHashData(hashHandle, buffer(0), bytesToRead, 0) = 0 Then GoTo CleanExit
        remainingBytes = remainingBytes - bytesToRead
    Loop

    Close #fileNumber
    fileNumber = 0

    hashLength = 32
    If CryptGetHashParam(hashHandle, cHP_HASHVAL, hashBytes(0), hashLength, 0) = 0 Then GoTo CleanExit

    For i = 0 To hashLength - 1
        Update_FileSha256 = Update_FileSha256 & LCase$(Right$("0" & Hex$(hashBytes(i)), 2))
    Next i

CleanExit:
    On Error Resume Next
    If fileNumber <> 0 Then Close #fileNumber
    If hashHandle <> 0 Then CryptDestroyHash hashHandle
    If providerHandle <> 0 Then CryptReleaseContext providerHandle, 0
    On Error GoTo 0
End Function
