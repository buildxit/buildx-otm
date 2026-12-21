Attribute VB_Name = "modBuildX_License"
Option Explicit

Private Const SECRET_SALT As String = "BUILDX_OTM_2026_SR_PRO_KEY_9917"
Private Const REG_APP As String = "BuildX_OTM_Pro"
Private Const REG_SEC As String = "License"
Private Const PW As String = "S@3700"

'-----------------------------------------------------------------------------
' Helper: Safely Unprotect / Re-Protect Sheets (UserInterfaceOnly:=True)
'-----------------------------------------------------------------------------
Private Function SafeUnprotectSheet(ByVal ws As Worksheet) As Boolean
    On Error Resume Next
    If Not ws.ProtectContents Then
        SafeUnprotectSheet = True
        Exit Function
    End If
    ws.Unprotect Password:=PW
    If ws.ProtectContents Then ws.Unprotect
    SafeUnprotectSheet = (Not ws.ProtectContents)
    On Error GoTo 0
End Function

Private Sub SafeProtectSheet(ByVal ws As Worksheet, Optional ByVal allowFilter As Boolean = False)
    On Error Resume Next
    If Not ws.ProtectContents Then
        ws.Protect Password:=PW, DrawingObjects:=True, Contents:=True, Scenarios:=True, _
                   UserInterfaceOnly:=True, AllowFiltering:=allowFilter, AllowSorting:=False
    End If
    On Error GoTo 0
End Sub

Private Function SafeUnprotect(ByVal ws As Worksheet) As Boolean
    SafeUnprotect = SafeUnprotectSheet(ws)
End Function

Private Sub SafeProtect(ByVal ws As Worksheet, Optional ByVal allowFilter As Boolean = False)
    SafeProtectSheet ws, allowFilter
End Sub

'-----------------------------------------------------------------------------
' Overflow-Safe Dual-Accumulator Rolling Hash (Identical to JS & Python)
'-----------------------------------------------------------------------------
Public Function RollingHash8(ByVal inputStr As String) As String
    Dim h1 As Long, h2 As Long
    Dim i As Long, chCode As Long

    h1 = 5381
    h2 = 8191
    For i = 1 To Len(inputStr)
        chCode = Asc(Mid$(inputStr, i, 1))
        h1 = (h1 * 31 + chCode) Mod 65521
        h2 = (h2 * 131 + chCode + i * 17) Mod 65519
    Next i

    RollingHash8 = Right$("0000" & Hex$(h1), 4) & Right$("0000" & Hex$(h2), 4)
End Function

'-----------------------------------------------------------------------------
' Unique PC Device ID (BX-XXXX-XXXX)
'-----------------------------------------------------------------------------
Public Function GetDeviceID() As String
    Dim fso As Object
    Dim drvSerial As String
    Dim rawID As String
    Dim hex8 As String

    On Error Resume Next
    Set fso = CreateObject("Scripting.FileSystemObject")
    drvSerial = CStr(fso.GetDrive("C:").SerialNumber)
    On Error GoTo 0

    If Trim$(drvSerial) <> "" Then
        rawID = Trim$(drvSerial) & "|" & Environ$("COMPUTERNAME")
    Else
        rawID = Environ$("COMPUTERNAME") & "|" & Environ$("USERNAME")
    End If

    hex8 = RollingHash8(UCase$(rawID))
    GetDeviceID = "BX-" & Left$(hex8, 4) & "-" & Right$(hex8, 4)
End Function

'-----------------------------------------------------------------------------
' Deterministic Activation Key: BX-YYYYMMDD-SXX-XXXXXXXX
'-----------------------------------------------------------------------------
Public Function ComputeActivationKey(ByVal deviceID As String, ByVal yyyymmdd As String, Optional ByVal keySeq As Long = 1) As String
    Dim seqTag As String
    Dim payload As String
    Dim hex8 As String

    If keySeq < 1 Then keySeq = 1
    If keySeq > 99 Then keySeq = 99
    seqTag = "S" & Right$("00" & CStr(keySeq), 2)
    payload = UCase$(Trim$(deviceID)) & "|" & Trim$(yyyymmdd) & "|" & seqTag & "|" & SECRET_SALT
    hex8 = RollingHash8(payload)
    ComputeActivationKey = "BX-" & Trim$(yyyymmdd) & "-" & seqTag & "-" & hex8
End Function

'-----------------------------------------------------------------------------
' Date & Seq Helpers
'-----------------------------------------------------------------------------
Private Function ParseYYYYMMDD(ByVal s As String) As Date
    ParseYYYYMMDD = DateSerial(CInt(Left$(s, 4)), CInt(Mid$(s, 5, 2)), CInt(Right$(s, 2)))
End Function

Private Function IsValidYYYYMMDD(ByVal s As String) As Boolean
    Dim d As Date
    If Len(s) <> 8 Then Exit Function
    If Not IsNumeric(s) Then Exit Function
    On Error GoTo BadDate
    d = ParseYYYYMMDD(s)
    IsValidYYYYMMDD = (Format$(d, "yyyymmdd") = s)
    Exit Function
BadDate:
    IsValidYYYYMMDD = False
End Function

Private Function GetMaxActiveSeq(ByVal wsLic As Worksheet) As Long
    Dim sheetSeq As Long, regSeq As Long
    sheetSeq = CLng(Val(wsLic.Range("B12").Value))
    regSeq = CLng(Val(GetSetting(REG_APP, REG_SEC, "ActiveKeySeq", "0")))
    If regSeq > sheetSeq Then
        GetMaxActiveSeq = regSeq
    Else
        GetMaxActiveSeq = sheetSeq
    End If
End Function

Private Sub SetWorkSheetsVisibility(ByVal showSheets As Boolean)
    Dim vis As XlSheetVisibility
    vis = IIf(showSheets, xlSheetVisible, xlSheetVeryHidden)
    ThisWorkbook.Worksheets("Dashboard").Visible = vis
    ThisWorkbook.Worksheets("Evaluation Result").Visible = vis
    ThisWorkbook.Worksheets("Data Sheet").Visible = vis
    ThisWorkbook.Worksheets("Saved Tenders").Visible = vis
    On Error Resume Next
    ThisWorkbook.Worksheets("Database").Visible = xlSheetVeryHidden
    ThisWorkbook.Worksheets("LicenseData").Visible = xlSheetVeryHidden
    On Error GoTo 0
End Sub

Public Sub ClearLocalLicenseRegistry()
    On Error Resume Next
    DeleteSetting REG_APP, REG_SEC
    On Error GoTo 0
End Sub

Public Function IsSubscriptionActive(Optional ByVal showPrompt As Boolean = False) As Boolean
    Dim wsLic As Worksheet
    Dim devID As String, todayStr As String
    Dim regLast As String, sheetLast As String, maxLast As String
    Dim actKey As String, expStr As String, boundID As String
    Dim regTrialExp As String, trialExp As String
    Dim keySeq As Long, maxSeq As Long

    On Error GoTo FailClosed
    Set wsLic = ThisWorkbook.Worksheets("LicenseData")
    devID = GetDeviceID()
    todayStr = Format$(Date, "yyyymmdd")

    regLast = Trim$(GetSetting(REG_APP, REG_SEC, "LastDate", ""))
    sheetLast = Trim$(CStr(wsLic.Range("B4").Value))
    maxLast = regLast
    If sheetLast > maxLast Then maxLast = sheetLast
    If maxLast <> "" And todayStr < maxLast Then GoTo FailClosed

    boundID = UCase$(Trim$(CStr(wsLic.Range("B1").Value)))
    actKey = UCase$(Trim$(CStr(wsLic.Range("B2").Value)))
    expStr = Trim$(CStr(wsLic.Range("B3").Value))
    maxSeq = GetMaxActiveSeq(wsLic)

    If actKey = "" Then
        Dim regBoundID As String, regActKey As String, regExpStr As String
        regBoundID = UCase$(Trim$(GetSetting(REG_APP, REG_SEC, "BoundDeviceID", "")))
        regActKey = UCase$(Trim$(GetSetting(REG_APP, REG_SEC, "ActivatedKey", "")))
        regExpStr = Trim$(GetSetting(REG_APP, REG_SEC, "LicenseExpiry", ""))
        If regBoundID = UCase$(devID) And regActKey <> "" And IsValidYYYYMMDD(regExpStr) Then
            boundID = regBoundID
            actKey = regActKey
            expStr = regExpStr
        End If
    End If

    If Len(actKey) = 24 And Left$(actKey, 3) = "BX-" And Mid$(actKey, 12, 2) = "-S" And IsValidYYYYMMDD(expStr) Then
        If IsNumeric(Mid$(actKey, 14, 2)) Then
            keySeq = CLng(Mid$(actKey, 14, 2))
            If actKey = ComputeActivationKey(devID, expStr, keySeq) And keySeq >= maxSeq Then
                If todayStr <= expStr And (boundID = "" Or boundID = UCase$(devID)) Then
                    IsSubscriptionActive = True
                    Exit Function
                End If
            End If
        End If
    End If

    regTrialExp = Trim$(GetSetting(REG_APP, REG_SEC, "TrialExpiry", ""))
    trialExp = ""
    If actKey = "TRIAL" And boundID = UCase$(devID) And IsValidYYYYMMDD(expStr) Then
        trialExp = expStr
    ElseIf IsValidYYYYMMDD(regTrialExp) Then
        trialExp = regTrialExp
    End If
    If trialExp <> "" And todayStr <= trialExp Then
        IsSubscriptionActive = True
        Exit Function
    End If

FailClosed:
    On Error Resume Next
    SetWorkSheetsVisibility False
    ThisWorkbook.Worksheets("Activation").Visible = xlSheetVisible
    ThisWorkbook.Worksheets("Activation").Activate
    If showPrompt Then
        MsgBox "Active subscription required (or license expired)." & vbCrLf & _
               "Please activate BuildX OTM PRO v3.5.0 on the Activation tab.", _
               vbExclamation, "Subscription Required"
    End If
    IsSubscriptionActive = False
End Function

Private Sub UpdateActivationUI(ByVal devID As String, ByVal statusText As String, ByVal expStr As String)
    Dim wsAct As Worksheet
    Dim expDate As Date
    Dim daysRem As Long

    Set wsAct = ThisWorkbook.Worksheets("Activation")
    If Not SafeUnprotect(wsAct) Then
        Exit Sub
    End If

    wsAct.Range("C5").Value = devID
    wsAct.Range("C6").Value = statusText

    If IsValidYYYYMMDD(expStr) Then
        expDate = ParseYYYYMMDD(expStr)
        wsAct.Range("C7").Value = expDate
        wsAct.Range("C7").NumberFormat = "dd-mmm-yyyy"
        daysRem = DateDiff("d", Date, expDate)
        If daysRem < 0 Then daysRem = 0
        wsAct.Range("C8").Value = daysRem & " Day(s)"
    Else
        wsAct.Range("C7").Value = "-"
        wsAct.Range("C8").Value = "0 Day(s)"
    End If

    SafeProtect wsAct, False
End Sub

'-----------------------------------------------------------------------------
' Workbook_Open Entry Point
'-----------------------------------------------------------------------------
Public Sub CheckLicenseOnOpen()
    Dim wsLic As Worksheet
    Dim devID As String, todayStr As String
    Dim regLast As String, sheetLast As String, maxLast As String
    Dim actKey As String, expStr As String, boundID As String
    Dim regTrialExp As String, trialExp As String
    Dim keySeq As Long, maxSeq As Long

    On Error GoTo ErrHandler
    Application.ScreenUpdating = False

    Set wsLic = ThisWorkbook.Worksheets("LicenseData")
    devID = GetDeviceID()
    todayStr = Format$(Date, "yyyymmdd")

    ' 1. Anti-Clock Tamper Check
    regLast = Trim$(GetSetting(REG_APP, REG_SEC, "LastDate", ""))
    sheetLast = Trim$(CStr(wsLic.Range("B4").Value))
    maxLast = regLast
    If sheetLast > maxLast Then maxLast = sheetLast

    If maxLast <> "" And todayStr < maxLast Then
        SetWorkSheetsVisibility False
        UpdateActivationUI devID, "LOCKED — CLOCK TAMPERED", ""
        ThisWorkbook.Worksheets("Activation").Activate
        MsgBox "System clock tampering detected!" & vbCrLf & _
               "Please restore your system date to " & Format$(ParseYYYYMMDD(maxLast), "dd-mmm-yyyy") & " or later.", _
               vbCritical, "BuildX Security Alert"
        GoTo CleanExit
    End If

    boundID = UCase$(Trim$(CStr(wsLic.Range("B1").Value)))
    actKey = UCase$(Trim$(CStr(wsLic.Range("B2").Value)))
    expStr = Trim$(CStr(wsLic.Range("B3").Value))
    maxSeq = GetMaxActiveSeq(wsLic)

    ' Fallback to per-PC Registry binding if sheet cells are blank (e.g., ReadOnly copy on same activated PC)
    If actKey = "" Then
        Dim regBoundID As String, regActKey As String, regExpStr As String
        regBoundID = UCase$(Trim$(GetSetting(REG_APP, REG_SEC, "BoundDeviceID", "")))
        regActKey = UCase$(Trim$(GetSetting(REG_APP, REG_SEC, "ActivatedKey", "")))
        regExpStr = Trim$(GetSetting(REG_APP, REG_SEC, "LicenseExpiry", ""))
        If regBoundID = UCase$(devID) And regActKey <> "" And IsValidYYYYMMDD(regExpStr) Then
            boundID = regBoundID
            actKey = regActKey
            expStr = regExpStr
        End If
    End If

    ' 2. Check Paid License First (Format: BX-YYYYMMDD-SXX-XXXXXXXX)
    If Len(actKey) = 24 And Left$(actKey, 3) = "BX-" And Mid$(actKey, 12, 2) = "-S" And IsValidYYYYMMDD(expStr) Then
        If IsNumeric(Mid$(actKey, 14, 2)) Then
            keySeq = CLng(Mid$(actKey, 14, 2))
            If actKey = ComputeActivationKey(devID, expStr, keySeq) And keySeq >= maxSeq Then
                If todayStr <= expStr Then
                    SafeUnprotect wsLic
                    wsLic.Range("B1").Value = devID
                    wsLic.Range("B2").Value = actKey
                    wsLic.Range("B3").Value = expStr
                    wsLic.Range("B4").Value = todayStr
                    wsLic.Range("B12").Value = keySeq
                    SafeProtect wsLic, False
                    SaveSetting REG_APP, REG_SEC, "LastDate", todayStr
                    SaveSetting REG_APP, REG_SEC, "ActiveKeySeq", CStr(keySeq)
                    SaveSetting REG_APP, REG_SEC, "BoundDeviceID", devID
                    SaveSetting REG_APP, REG_SEC, "ActivatedKey", actKey
                    SaveSetting REG_APP, REG_SEC, "LicenseExpiry", expStr
                    SetWorkSheetsVisibility True
                    UpdateActivationUI devID, "ACTIVE (PRO)", expStr
                    ThisWorkbook.Worksheets("Dashboard").Activate
                    GoTo CleanExit
                Else
                    SetWorkSheetsVisibility False
                    UpdateActivationUI devID, "LICENSE EXPIRED", expStr
                    ThisWorkbook.Worksheets("Activation").Activate
                    GoTo CleanExit
                End If
            End If
        End If
    End If

    ' 3. Check Active 10-Day Free Trial
    regTrialExp = Trim$(GetSetting(REG_APP, REG_SEC, "TrialExpiry", ""))
    trialExp = ""
    If actKey = "TRIAL" And boundID = UCase$(devID) And IsValidYYYYMMDD(expStr) Then
        trialExp = expStr
    ElseIf IsValidYYYYMMDD(regTrialExp) Then
        trialExp = regTrialExp
    End If

    If trialExp <> "" Then
        If todayStr <= trialExp Then
            SafeUnprotect wsLic
            wsLic.Range("B1").Value = devID
            wsLic.Range("B2").Value = "TRIAL"
            wsLic.Range("B3").Value = trialExp
            wsLic.Range("B4").Value = todayStr
            wsLic.Range("B5").Value = "YES"
            SafeProtect wsLic, False
            SaveSetting REG_APP, REG_SEC, "LastDate", todayStr
            SetWorkSheetsVisibility True
            UpdateActivationUI devID, "FREE TRIAL (ACTIVE)", trialExp
            ThisWorkbook.Worksheets("Dashboard").Activate
            GoTo CleanExit
        Else
            SetWorkSheetsVisibility False
            UpdateActivationUI devID, "TRIAL EXPIRED", trialExp
            ThisWorkbook.Worksheets("Activation").Activate
            GoTo CleanExit
        End If
    End If

    ' 4. Not Activated / Copied to New PC
    SetWorkSheetsVisibility False
    UpdateActivationUI devID, "NOT ACTIVATED", ""
    ThisWorkbook.Worksheets("Activation").Activate

CleanExit:
    Application.ScreenUpdating = True
    Exit Sub

ErrHandler:
    SetWorkSheetsVisibility False
    ThisWorkbook.Worksheets("Activation").Activate
    Resume CleanExit
End Sub

'-----------------------------------------------------------------------------
' One-Time 10-Day Free Trial (Registry + LicenseData Locked)
'-----------------------------------------------------------------------------
Public Sub StartFreeTrial()
    Dim wsLic As Worksheet
    Dim devID As String, todayStr As String, trialExpiry As String
    Dim regTrialStart As String, sheetTrialUsed As String

    On Error GoTo ErrHandler
    Set wsLic = ThisWorkbook.Worksheets("LicenseData")
    devID = GetDeviceID()
    todayStr = Format$(Date, "yyyymmdd")

    regTrialStart = Trim$(GetSetting(REG_APP, REG_SEC, "TrialStart", ""))
    sheetTrialUsed = UCase$(Trim$(CStr(wsLic.Range("B5").Value)))

    If regTrialStart <> "" Or sheetTrialUsed = "YES" Then
        MsgBox "10-Day Free Trial has already been used on this PC." & vbCrLf & _
               "Please contact BuildX Engineering Ltd. (WhatsApp: 01711-370852) for an Activation Key.", _
               vbExclamation, "Trial Unavailable"
        Exit Sub
    End If

    trialExpiry = Format$(DateAdd("d", 10, Date), "yyyymmdd")

    SaveSetting REG_APP, REG_SEC, "TrialStart", todayStr
    SaveSetting REG_APP, REG_SEC, "TrialExpiry", trialExpiry
    SaveSetting REG_APP, REG_SEC, "LastDate", todayStr

    SafeUnprotect wsLic
    wsLic.Range("B1").Value = devID
    wsLic.Range("B2").Value = "TRIAL"
    wsLic.Range("B3").Value = trialExpiry
    wsLic.Range("B4").Value = todayStr
    wsLic.Range("B5").Value = "YES"
    SafeProtect wsLic, False

    SetWorkSheetsVisibility True
    UpdateActivationUI devID, "FREE TRIAL (ACTIVE)", trialExpiry
    ThisWorkbook.Worksheets("Dashboard").Activate
    If Not ThisWorkbook.ReadOnly Then ThisWorkbook.Save

    MsgBox "10-Day Free Trial Activated!" & vbCrLf & _
           "Valid until: " & Format$(ParseYYYYMMDD(trialExpiry), "dd-mmm-yyyy"), _
           vbInformation, "BuildX Free Trial"
    Exit Sub

ErrHandler:
    MsgBox "Error activating free trial: " & Err.Description, vbCritical, "Trial Error"
End Sub

'-----------------------------------------------------------------------------
' Activate / Update Paid Subscription Key (Supports Sequence Superseding)
'-----------------------------------------------------------------------------
Public Sub ActivateLicense()
    Dim wsAct As Worksheet, wsLic As Worksheet
    Dim devID As String, userKey As String, yyyymmdd As String, expectedKey As String
    Dim seqStr As String, todayStr As String
    Dim newSeq As Long, maxSeq As Long

    On Error GoTo ErrHandler
    Set wsAct = ThisWorkbook.Worksheets("Activation")
    Set wsLic = ThisWorkbook.Worksheets("LicenseData")

    devID = GetDeviceID()
    todayStr = Format$(Date, "yyyymmdd")
    userKey = UCase$(Trim$(CStr(wsAct.Range("C10").Value)))

    If Len(userKey) <> 24 Or Left$(userKey, 3) <> "BX-" Or Mid$(userKey, 12, 2) <> "-S" Or Mid$(userKey, 16, 1) <> "-" Then
        MsgBox "Invalid key format. Expected: BX-YYYYMMDD-S01-XXXXXXXX", vbExclamation, "Invalid Key"
        Exit Sub
    End If

    yyyymmdd = Mid$(userKey, 4, 8)
    seqStr = Mid$(userKey, 14, 2)
    If Not IsValidYYYYMMDD(yyyymmdd) Or Not IsNumeric(seqStr) Then
        MsgBox "Invalid expiry date or sequence number in activation key.", vbExclamation, "Invalid Key"
        Exit Sub
    End If

    newSeq = CLng(seqStr)
    If newSeq < 1 Then
        MsgBox "Invalid key sequence number.", vbExclamation, "Invalid Key"
        Exit Sub
    End If

    expectedKey = ComputeActivationKey(devID, yyyymmdd, newSeq)
    If userKey <> expectedKey Then
        MsgBox "Activation key does not match this PC's Device ID (" & devID & ").", _
               vbCritical, "Activation Failed"
        Exit Sub
    End If

    If yyyymmdd < todayStr Then
        MsgBox "This activation key has already expired (" & Format$(ParseYYYYMMDD(yyyymmdd), "dd-mmm-yyyy") & ").", _
               vbExclamation, "Key Expired"
        Exit Sub
    End If

    maxSeq = GetMaxActiveSeq(wsLic)
    If newSeq < maxSeq Then
        MsgBox "This key (S" & Right$("00" & CStr(newSeq), 2) & ") has been superseded by a newer key (S" & _
               Right$("00" & CStr(maxSeq), 2) & ")." & vbCrLf & "Please use your latest Activation Key.", _
               vbExclamation, "Superseded Key"
        Exit Sub
    End If

    SafeUnprotect wsLic
    wsLic.Range("B1").Value = devID
    wsLic.Range("B2").Value = userKey
    wsLic.Range("B3").Value = yyyymmdd
    wsLic.Range("B4").Value = todayStr
    wsLic.Range("B12").Value = newSeq
    SafeProtect wsLic, False
    SaveSetting REG_APP, REG_SEC, "LastDate", todayStr
    SaveSetting REG_APP, REG_SEC, "ActiveKeySeq", CStr(newSeq)
    SaveSetting REG_APP, REG_SEC, "BoundDeviceID", devID
    SaveSetting REG_APP, REG_SEC, "ActivatedKey", userKey
    SaveSetting REG_APP, REG_SEC, "LicenseExpiry", yyyymmdd

    If SafeUnprotect(wsAct) Then
        wsAct.Range("C10").ClearContents
        SafeProtect wsAct, False
    End If

    SetWorkSheetsVisibility True
    UpdateActivationUI devID, "ACTIVE (PRO)", yyyymmdd
    ThisWorkbook.Worksheets("Dashboard").Activate
    If Not ThisWorkbook.ReadOnly Then ThisWorkbook.Save

    MsgBox "BuildX OTM PRO v3.5.0 Activated! (Key Seq: S" & Right$("00" & CStr(newSeq), 2) & ")" & vbCrLf & _
           "Valid until: " & Format$(ParseYYYYMMDD(yyyymmdd), "dd-mmm-yyyy"), _
           vbInformation, "Activation Successful"
    Exit Sub

ErrHandler:
    MsgBox "Activation error: " & Err.Description, vbCritical, "Activation Error"
End Sub

'-----------------------------------------------------------------------------
' Copy Device ID to Clipboard
'-----------------------------------------------------------------------------
Public Sub CopyDeviceID()
    Dim devID As String
    devID = GetDeviceID()

    On Error Resume Next
    CreateObject("htmlfile").ParentWindow.ClipboardData.SetData "text", devID
    On Error GoTo 0

    MsgBox "Your PC Device ID has been copied to clipboard:" & vbCrLf & vbCrLf & devID, _
           vbInformation, "Device ID Copied"
End Sub

'-----------------------------------------------------------------------------
' Macro-Off Splash Screen Protection on Close
'-----------------------------------------------------------------------------
Public Sub LockSheetsOnClose()
    Dim wsLic As Worksheet
    Dim todayStr As String, regLast As String, sheetLast As String, maxLast As String

    On Error Resume Next
    Set wsLic = ThisWorkbook.Worksheets("LicenseData")
    todayStr = Format$(Date, "yyyymmdd")
    regLast = Trim$(GetSetting(REG_APP, REG_SEC, "LastDate", ""))
    sheetLast = Trim$(CStr(wsLic.Range("B4").Value))
    maxLast = regLast
    If sheetLast > maxLast Then maxLast = sheetLast

    If maxLast = "" Or todayStr >= maxLast Then
        SafeUnprotect wsLic
        wsLic.Range("B4").Value = todayStr
        SafeProtect wsLic, False
        SaveSetting REG_APP, REG_SEC, "LastDate", todayStr
    End If

    ThisWorkbook.Worksheets("Activation").Visible = xlSheetVisible
    ThisWorkbook.Worksheets("About Us").Visible = xlSheetVisible
    ThisWorkbook.Worksheets("Activation").Activate
    SetWorkSheetsVisibility False
    On Error GoTo 0
End Sub
