Attribute VB_Name = "modBuildX_AppMode"
Option Explicit

Public IsLoggedIn As Boolean
Public DevModeUI As Boolean

'-----------------------------------------------------------------------------
' Apply Sheet-Level App View (Hide Row/Col Headings & Bottom Tabs)
'-----------------------------------------------------------------------------
Public Sub ApplySheetAppView(Optional ByVal ws As Worksheet = Nothing)
    On Error Resume Next
    If DevModeUI Then Exit Sub
    If Not ActiveWindow Is Nothing Then
        ActiveWindow.DisplayHeadings = False
        ActiveWindow.DisplayWorkbookTabs = False
    End If
    On Error GoTo 0
End Sub

'-----------------------------------------------------------------------------
' Full Desktop App Mode (Hide Ribbon, Formula Bar, Status Bar, Headings, Tabs)
'-----------------------------------------------------------------------------
Public Sub EnableAppMode()
    On Error Resume Next
    DevModeUI = False
    Application.ExecuteExcel4Macro "SHOW.TOOLBAR(""Ribbon"", False)"
    Application.DisplayFormulaBar = False
    Application.DisplayStatusBar = False
    Application.Caption = "BuildX OTM Tender Evaluation PRO v3.5.0"
    ApplySheetAppView
    Application.OnKey "^+d", "modBuildX_AppMode.ToggleDevExcelUI"
    On Error GoTo 0
End Sub

Public Sub DisableAppMode()
    On Error Resume Next
    Application.ExecuteExcel4Macro "SHOW.TOOLBAR(""Ribbon"", True)"
    Application.DisplayFormulaBar = True
    Application.DisplayStatusBar = True
    Application.Caption = ""
    If Not ActiveWindow Is Nothing Then
        ActiveWindow.DisplayHeadings = True
        ActiveWindow.DisplayWorkbookTabs = True
    End If
    Application.OnKey "^+d"
    On Error GoTo 0
End Sub

'-----------------------------------------------------------------------------
' Developer Emergency Toggle (Ctrl + Shift + D)
'-----------------------------------------------------------------------------
Public Sub ToggleDevExcelUI()
    On Error Resume Next
    If DevModeUI Then
        EnableAppMode
    Else
        DevModeUI = True
        Application.ExecuteExcel4Macro "SHOW.TOOLBAR(""Ribbon"", True)"
        Application.DisplayFormulaBar = True
        Application.DisplayStatusBar = True
        Application.Caption = "BuildX OTM PRO [DEV MODE]"
        If Not ActiveWindow Is Nothing Then
            ActiveWindow.DisplayHeadings = True
            ActiveWindow.DisplayWorkbookTabs = True
        End If
        Application.OnKey "^+d", "modBuildX_AppMode.ToggleDevExcelUI"
    End If
    On Error GoTo 0
End Sub

'-----------------------------------------------------------------------------
' 1-Click Print Report & Change Password Triggers
'-----------------------------------------------------------------------------
Public Sub PrintActiveReport()
    On Error Resume Next
    Application.Dialogs(xlDialogPrint).Show
    On Error GoTo 0
End Sub

Public Sub OpenChangePasswordForm()
    On Error GoTo ErrHandler
    frmChangePass.Show vbModal
    Exit Sub
ErrHandler:
    MsgBox "Unable to open Change Password dialog: " & Err.Description, vbExclamation, "Error"
End Sub

Public Sub OpenEGPPortal()
    On Error GoTo ErrHandler
    ThisWorkbook.FollowHyperlink Address:="https://www.eprocure.gov.bd/", NewWindow:=True
    Exit Sub
ErrHandler:
    MsgBox "Unable to open Bangladesh e-GP Portal: " & Err.Description, vbExclamation, "e-GP Portal"
End Sub
