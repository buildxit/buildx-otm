Attribute VB_Name = "modBuildX_Updater"
Option Explicit

Public Const GITHUB_REPO_OWNER As String = "buildxit"
Public Const GITHUB_REPO_NAME As String = "buildx-otm"
Public Const APP_VERSION As String = "3.5.0"
Public Const VERSION_JSON_URL As String = "https://raw.githubusercontent.com/buildxit/buildx-otm/main/version.json"
Public Const LATEST_DOWNLOAD_URL As String = "https://github.com/buildxit/buildx-otm/releases/latest/download/BuildX_OTM_Tender_Evaluation_PRO_250.xlsm"
Private Const SHEET_PW As String = "S@3700"

Public UpdateDismissedThisSession As Boolean

'-----------------------------------------------------------------------------
' Entry & Manual Update Checks
'-----------------------------------------------------------------------------
Public Sub CheckForUpdatesOnEntry()
    Dim jsonTxt As String, remoteVer As String, dlUrl As String, relDate As String, chgLog As String
    If UpdateDismissedThisSession Then Exit Sub

    jsonTxt = FetchTextQuiet(VERSION_JSON_URL, 2500)
    If jsonTxt = "" Then Exit Sub

    remoteVer = ExtractJsonField(jsonTxt, "version")
    If Not IsNewerVersion(remoteVer, APP_VERSION) Then Exit Sub

    dlUrl = ExtractJsonField(jsonTxt, "download_url")
    If dlUrl = "" Then dlUrl = LATEST_DOWNLOAD_URL
    relDate = ExtractJsonField(jsonTxt, "release_date")
    chgLog = ExtractJsonField(jsonTxt, "changelog")

    ShowUpdatePrompt remoteVer, dlUrl, relDate, chgLog
End Sub

Public Sub CheckForUpdatesManual()
    Dim jsonTxt As String, remoteVer As String, dlUrl As String, relDate As String, chgLog As String

    Application.StatusBar = "BuildX: Checking GitHub for updates..."
    jsonTxt = FetchTextQuiet(VERSION_JSON_URL, 4000)
    Application.StatusBar = False

    If jsonTxt = "" Then
        MsgBox "Unable to reach GitHub update server." & vbCrLf & _
               "Please check your internet connection and try again.", _
               vbExclamation, "Check for Updates"
        Exit Sub
    End If

    remoteVer = ExtractJsonField(jsonTxt, "version")
    If remoteVer = "" Then
        MsgBox "Update metadata could not be parsed from GitHub.", vbExclamation, "Check for Updates"
        Exit Sub
    End If

    If Not IsNewerVersion(remoteVer, APP_VERSION) Then
        MsgBox "You are running the latest version: BuildX OTM PRO v" & APP_VERSION & ".", _
               vbInformation, "Up to Date"
        Exit Sub
    End If

    dlUrl = ExtractJsonField(jsonTxt, "download_url")
    If dlUrl = "" Then dlUrl = LATEST_DOWNLOAD_URL
    relDate = ExtractJsonField(jsonTxt, "release_date")
    chgLog = ExtractJsonField(jsonTxt, "changelog")

    ShowUpdatePrompt remoteVer, dlUrl, relDate, chgLog
End Sub

Private Sub ShowUpdatePrompt(ByVal remoteVer As String, ByVal dlUrl As String, _
                             ByVal relDate As String, ByVal chgLog As String)
    Dim frm As Object
    Dim ans As VbMsgBoxResult

    On Error GoTo MsgFallback
    Set frm = VBA.UserForms.Add("frmUpdateNotice")
    frm.SetUpdateInfo APP_VERSION, remoteVer, relDate, chgLog
    frm.Show vbModal
    If frm.UserAction = "UPDATE" Then
        Unload frm
        PerformSelfUpdate dlUrl
    Else
        UpdateDismissedThisSession = True
        Unload frm
    End If
    Exit Sub

MsgFallback:
    ans = MsgBox("A new version of BuildX OTM PRO is available!" & vbCrLf & vbCrLf & _
                 "Current Version: v" & APP_VERSION & vbCrLf & _
                 "Latest Version:  v" & remoteVer & IIf(relDate <> "", " (" & relDate & ")", "") & vbCrLf & _
                 IIf(chgLog <> "", vbCrLf & "What's New:" & vbCrLf & chgLog & vbCrLf, "") & vbCrLf & _
                 "Click Yes to Update Now (your saved tenders, inputs, and license will be preserved), or No to Remind Later.", _
                 vbYesNo + vbInformation, "BuildX Update Available")
    If ans = vbYes Then
        PerformSelfUpdate dlUrl
    Else
        UpdateDismissedThisSession = True
    End If
End Sub

'-----------------------------------------------------------------------------
' Safe Auto-Update & Full Data Migration
'-----------------------------------------------------------------------------
Public Sub PerformSelfUpdate(Optional ByVal downloadUrl As String = "")
    Dim fso As Object, wsh As Object
    Dim tmpDir As String, newXlsm As String, migXlsx As String, vbsPath As String
    Dim targetPath As String

    On Error GoTo ErrHandler
    If ThisWorkbook.Path = "" Or ThisWorkbook.ReadOnly Then
        MsgBox "Please save a writable local copy of the workbook before auto-updating.", _
               vbExclamation, "Update Cancelled"
        Exit Sub
    End If

    If Trim$(downloadUrl) = "" Then downloadUrl = LATEST_DOWNLOAD_URL
    Set fso = CreateObject("Scripting.FileSystemObject")
    tmpDir = fso.GetSpecialFolder(2)
    newXlsm = tmpDir & "\BuildX_Update_New.xlsm"
    migXlsx = tmpDir & "\BuildX_Migration.xlsx"
    vbsPath = tmpDir & "\buildx_apply_update.vbs"
    targetPath = ThisWorkbook.FullName

    Application.StatusBar = "BuildX: Downloading update from GitHub..."
    If Not DownloadBinaryFile(downloadUrl, newXlsm, 20000) Then
        Application.StatusBar = False
        MsgBox "Failed to download the update package from GitHub." & vbCrLf & downloadUrl, _
               vbCritical, "Update Download Failed"
        Exit Sub
    End If

    If Not VerifyZipHeader(newXlsm) Then
        Application.StatusBar = False
        MsgBox "Downloaded update file failed integrity verification.", vbCritical, "Update Failed"
        Exit Sub
    End If

    Application.StatusBar = "BuildX: Exporting saved tenders, inputs, and license..."
    ExportMigrationWorkbook migXlsx

    WriteDetachedUpdaterVbs vbsPath, targetPath, newXlsm, migXlsx
    Application.StatusBar = False

    Set wsh = CreateObject("WScript.Shell")
    wsh.Run "wscript.exe //B """ & vbsPath & """", 1, False

    Application.DisplayAlerts = False
    ThisWorkbook.Close SaveChanges:=False
    Exit Sub

ErrHandler:
    Application.StatusBar = False
    MsgBox "Auto-update error: " & Err.Description, vbCritical, "Update Error"
End Sub

Private Sub ExportMigrationWorkbook(ByVal migPath As String)
    Dim wbMig As Workbook
    Dim wsLicSrc As Worksheet, wsDataSrc As Worksheet, wsDbSrc As Worksheet
    Dim wsLicDst As Worksheet, wsDataDst As Worksheet, wsDbDst As Worksheet
    Dim lastDbRow As Long, lastDbCol As Long, r As Long
    Dim cell As Range

    On Error Resume Next
    If Dir(migPath) <> "" Then Kill migPath
    On Error GoTo 0

    Application.ScreenUpdating = False
    Set wbMig = Application.Workbooks.Add(xlWBATWorksheet)
    Set wsLicDst = wbMig.Worksheets(1)
    wsLicDst.Name = "Lic"
    Set wsDataDst = wbMig.Worksheets.Add(After:=wsLicDst)
    wsDataDst.Name = "Data"
    Set wsDbDst = wbMig.Worksheets.Add(After:=wsDataDst)
    wsDbDst.Name = "DB"

    Set wsLicSrc = ThisWorkbook.Worksheets("LicenseData")
    wsLicDst.Range("A1:B20").Value = wsLicSrc.Range("A1:B20").Value

    Set wsDataSrc = ThisWorkbook.Worksheets("Data Sheet")
    wsDataDst.Range("A1").Value = wsDataSrc.Range("C3").Value
    wsDataDst.Range("A2").Value = wsDataSrc.Range("C4").Value
    wsDataDst.Range("A3").Value = wsDataSrc.Range("C5").Value
    wsDataDst.Range("A4").Value = wsDataSrc.Range("C6").Value
    For r = 11 To 260
        Set cell = wsDataSrc.Cells(r, "B")
        If Not cell.HasFormula Then wsDataDst.Cells(r, "B").Value = cell.Value
        Set cell = wsDataSrc.Cells(r, "C")
        If Not cell.HasFormula Then wsDataDst.Cells(r, "C").Value = cell.Value
        Set cell = wsDataSrc.Cells(r, "E")
        If Not cell.HasFormula Then wsDataDst.Cells(r, "E").Value = cell.Value
    Next r

    Set wsDbSrc = ThisWorkbook.Worksheets("Database")
    lastDbRow = wsDbSrc.Cells(wsDbSrc.Rows.Count, "A").End(xlUp).Row
    lastDbCol = wsDbSrc.UsedRange.Columns.Count
    If lastDbRow >= 1 And lastDbCol >= 1 Then
        wsDbDst.Range(wsDbDst.Cells(1, 1), wsDbDst.Cells(lastDbRow, lastDbCol)).Value = _
            wsDbSrc.Range(wsDbSrc.Cells(1, 1), wsDbSrc.Cells(lastDbRow, lastDbCol)).Value
    End If

    Application.DisplayAlerts = False
    wbMig.SaveAs Filename:=migPath, FileFormat:=51 ' xlOpenXMLWorkbook (.xlsx)
    wbMig.Close SaveChanges:=False
    Application.DisplayAlerts = True
    Application.ScreenUpdating = True
End Sub

Private Sub WriteDetachedUpdaterVbs(ByVal vbsPath As String, ByVal targetPath As String, _
                                    ByVal newXlsm As String, ByVal migXlsx As String)
    Dim fso As Object, ts As Object
    Set fso = CreateObject("Scripting.FileSystemObject")
    Set ts = fso.CreateTextFile(vbsPath, True, False)

    ts.WriteLine "Option Explicit"
    ts.WriteLine "Dim fso, targetPath, newXlsm, migXlsx, bakPath, i, xl, wbNew, wbMig"
    ts.WriteLine "Set fso = CreateObject(""Scripting.FileSystemObject"")"
    ts.WriteLine "targetPath = """ & Replace(targetPath, """", """""") & """"
    ts.WriteLine "newXlsm = """ & Replace(newXlsm, """", """""") & """"
    ts.WriteLine "migXlsx = """ & Replace(migXlsx, """", """""") & """"
    ts.WriteLine "bakPath = fso.GetSpecialFolder(2) & ""\BuildX_PreUpdate_Backup.xlsm"""
    ts.WriteLine ""
    ts.WriteLine "For i = 1 To 60"
    ts.WriteLine "    WScript.Sleep 500"
    ts.WriteLine "    On Error Resume Next"
    ts.WriteLine "    If fso.FileExists(targetPath) Then fso.CopyFile targetPath, bakPath, True"
    ts.WriteLine "    fso.CopyFile newXlsm, targetPath, True"
    ts.WriteLine "    If Err.Number = 0 Then Exit For"
    ts.WriteLine "    Err.Clear"
    ts.WriteLine "    On Error GoTo 0"
    ts.WriteLine "Next"
    ts.WriteLine ""
    ts.WriteLine "On Error Resume Next"
    ts.WriteLine "Set xl = CreateObject(""Excel.Application"")"
    ts.WriteLine "xl.Visible = False"
    ts.WriteLine "xl.DisplayAlerts = False"
    ts.WriteLine "xl.EnableEvents = False"
    ts.WriteLine "Set wbNew = xl.Workbooks.Open(targetPath)"
    ts.WriteLine "Set wbMig = xl.Workbooks.Open(migXlsx)"
    ts.WriteLine ""
    ts.WriteLine "Sub Unprot(ws)"
    ts.WriteLine "    On Error Resume Next"
    ts.WriteLine "    If ws.ProtectContents Then ws.Unprotect """ & SHEET_PW & """"
    ts.WriteLine "    If ws.ProtectContents Then ws.Unprotect """""
    ts.WriteLine "End Sub"
    ts.WriteLine "Sub Prot(ws, allowF)"
    ts.WriteLine "    On Error Resume Next"
    ts.WriteLine "    ws.Protect """ & SHEET_PW & """, True, True, True, False, False, False, False, False, False, False, False, False, False, allowF, False"
    ts.WriteLine "End Sub"
    ts.WriteLine ""
    ts.WriteLine "Dim wsLic, wsData, wsDB, lastR, lastC"
    ts.WriteLine "Set wsLic = wbNew.Worksheets(""LicenseData"")"
    ts.WriteLine "Unprot wsLic"
    ts.WriteLine "wsLic.Range(""A1:B20"").Value = wbMig.Worksheets(""Lic"").Range(""A1:B20"").Value"
    ts.WriteLine "Prot wsLic, False"
    ts.WriteLine ""
    ts.WriteLine "Set wsData = wbNew.Worksheets(""Data Sheet"")"
    ts.WriteLine "Unprot wsData"
    ts.WriteLine "wsData.Range(""C3"").Value = wbMig.Worksheets(""Data"").Range(""A1"").Value"
    ts.WriteLine "wsData.Range(""C4"").Value = wbMig.Worksheets(""Data"").Range(""A2"").Value"
    ts.WriteLine "wsData.Range(""C5"").Value = wbMig.Worksheets(""Data"").Range(""A3"").Value"
    ts.WriteLine "wsData.Range(""C6"").Value = wbMig.Worksheets(""Data"").Range(""A4"").Value"
    ts.WriteLine "wsData.Range(""B11:B260"").Value = wbMig.Worksheets(""Data"").Range(""B11:B260"").Value"
    ts.WriteLine "wsData.Range(""C11:C260"").Value = wbMig.Worksheets(""Data"").Range(""C11:C260"").Value"
    ts.WriteLine "wsData.Range(""E11:E260"").Value = wbMig.Worksheets(""Data"").Range(""E11:E260"").Value"
    ts.WriteLine "Prot wsData, True"
    ts.WriteLine ""
    ts.WriteLine "Set wsDB = wbNew.Worksheets(""Database"")"
    ts.WriteLine "Unprot wsDB"
    ts.WriteLine "lastR = wbMig.Worksheets(""DB"").Cells(wbMig.Worksheets(""DB"").Rows.Count, 1).End(-4162).Row"
    ts.WriteLine "lastC = wbMig.Worksheets(""DB"").UsedRange.Columns.Count"
    ts.WriteLine "If lastR >= 1 And lastC >= 1 Then"
    ts.WriteLine "    wsDB.Range(wsDB.Cells(1, 1), wsDB.Cells(lastR, lastC)).Value = wbMig.Worksheets(""DB"").Range(wbMig.Worksheets(""DB"").Cells(1, 1), wbMig.Worksheets(""DB"").Cells(lastR, lastC)).Value"
    ts.WriteLine "End If"
    ts.WriteLine "Prot wsDB, False"
    ts.WriteLine ""
    ts.WriteLine "xl.Run ""'"" & wbNew.Name & ""'!RefreshSavedList"""
    ts.WriteLine "xl.CalculateFull"
    ts.WriteLine "wbMig.Close False"
    ts.WriteLine "wbNew.Save"
    ts.WriteLine "wbNew.Close False"
    ts.WriteLine "xl.EnableEvents = True"
    ts.WriteLine "xl.Visible = True"
    ts.WriteLine "xl.Workbooks.Open targetPath"
    ts.WriteLine "If fso.FileExists(newXlsm) Then fso.DeleteFile newXlsm, True"
    ts.WriteLine "If fso.FileExists(migXlsx) Then fso.DeleteFile migXlsx, True"
    ts.Close
End Sub

'-----------------------------------------------------------------------------
' HTTP & Semantic Version Helpers
'-----------------------------------------------------------------------------
Public Function IsNewerVersion(ByVal remoteVer As String, ByVal localVer As String) As Boolean
    Dim rParts() As String, lParts() As String
    Dim i As Long, rv As Long, lv As Long

    remoteVer = Trim$(Replace$(LCase$(remoteVer), "v", ""))
    localVer = Trim$(Replace$(LCase$(localVer), "v", ""))
    If remoteVer = "" Or localVer = "" Then Exit Function

    rParts = Split(remoteVer, ".")
    lParts = Split(localVer, ".")
    For i = 0 To 2
        rv = IIf(i <= UBound(rParts), CLng(Val(rParts(i))), 0)
        lv = IIf(i <= UBound(lParts), CLng(Val(lParts(i))), 0)
        If rv > lv Then
            IsNewerVersion = True
            Exit Function
        ElseIf rv < lv Then
            IsNewerVersion = False
            Exit Function
        End If
    Next i
End Function

Public Function ExtractJsonField(ByVal jsonTxt As String, ByVal keyName As String) As String
    Dim pat As String, p As Long, q1 As Long, q2 As Long
    pat = """" & keyName & """"
    p = InStr(1, jsonTxt, pat, vbTextCompare)
    If p = 0 Then Exit Function
    p = InStr(p + Len(pat), jsonTxt, ":")
    If p = 0 Then Exit Function
    q1 = InStr(p + 1, jsonTxt, """")
    If q1 = 0 Then Exit Function
    q2 = q1 + 1
    Do While q2 <= Len(jsonTxt)
        If Mid$(jsonTxt, q2, 1) = """" And Mid$(jsonTxt, q2 - 1, 1) <> "\" Then Exit Do
        q2 = q2 + 1
    Loop
    If q2 > q1 And q2 <= Len(jsonTxt) Then
        ExtractJsonField = Replace$(Replace$(Mid$(jsonTxt, q1 + 1, q2 - q1 - 1), "\n", vbCrLf), "\""", """")
    End If
End Function

Private Function FetchTextQuiet(ByVal url As String, ByVal timeoutMs As Long) As String
    Dim http As Object
    On Error Resume Next
    Set http = CreateObject("MSXML2.ServerXMLHTTP.6.0")
    If http Is Nothing Then Set http = CreateObject("WinHttp.WinHttpRequest.5.1")
    If http Is Nothing Then Exit Function
    http.setTimeouts timeoutMs, timeoutMs, timeoutMs, timeoutMs
    http.Open "GET", url, False
    http.setRequestHeader "Cache-Control", "no-cache"
    http.send
    If http.Status = 200 Then
        FetchTextQuiet = CStr(http.responseText)
    End If
    On Error GoTo 0
End Function

Private Function DownloadBinaryFile(ByVal url As String, ByVal destPath As String, ByVal timeoutMs As Long) As Boolean
    Dim http As Object, stm As Object
    On Error GoTo FailExit
    Set http = CreateObject("MSXML2.ServerXMLHTTP.6.0")
    http.setTimeouts timeoutMs, timeoutMs, timeoutMs, timeoutMs
    http.Open "GET", url, False
    http.send
    If http.Status <> 200 Then Exit Function

    If Dir(destPath) <> "" Then Kill destPath
    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 1 ' adTypeBinary
    stm.Open
    stm.Write http.responseBody
    stm.SaveToFile destPath, 2 ' adSaveCreateOverWrite
    stm.Close

    DownloadBinaryFile = (Dir(destPath) <> "" And FileLen(destPath) > 100000)
FailExit:
End Function

Private Function VerifyZipHeader(ByVal filePath As String) As Boolean
    Dim fNum As Integer, b1 As Byte, b2 As Byte
    On Error GoTo FailExit
    If Dir(filePath) = "" Then Exit Function
    fNum = FreeFile
    Open filePath For Binary Access Read As #fNum
    Get #fNum, 1, b1
    Get #fNum, 2, b2
    Close #fNum
    VerifyZipHeader = (b1 = &H50 And b2 = &H4B) ' "PK"
FailExit:
End Function
