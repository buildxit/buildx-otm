Option Explicit

Private Sub Workbook_Open()
    modBuildX_AppMode.IsLoggedIn = False
    Application.ScreenUpdating = False
    modBuildX_AppMode.EnableAppMode

    On Error Resume Next
    With ThisWorkbook.Worksheets("Activation")
        .Visible = xlSheetVisible
        .Activate
        .Range("A2").Select
    End With
    On Error GoTo 0
    Application.ScreenUpdating = True

    frmLogin.Show vbModal
    If Not modBuildX_AppMode.IsLoggedIn Then
        modBuildX_AppMode.DisableAppMode
        Application.DisplayAlerts = False
        ThisWorkbook.Close SaveChanges:=False
        Exit Sub
    End If

    modBuildX_License.CheckLicenseOnOpen
    modBuildX_OTM.ApplyDataSheetInputHighlight True
    modBuildX_Updater.CheckForUpdatesOnEntry
End Sub

Private Sub Workbook_BeforePrint(Cancel As Boolean)
    On Error Resume Next
    modBuildX_OTM.ApplyDataSheetInputHighlight False
    Application.OnTime Now, "'" & Me.Name & "'!modBuildX_OTM.RestoreDataSheetInputHighlight"
End Sub

Private Sub Workbook_Activate()
    If Not modBuildX_AppMode.DevModeUI Then
        modBuildX_AppMode.EnableAppMode
    End If
End Sub

Private Sub Workbook_SheetActivate(ByVal Sh As Object)
    If Sh.Name = "Dashboard" Or Sh.Name = "Evaluation Result" Or Sh.Name = "Data Sheet" Or Sh.Name = "Saved Tenders" Or Sh.Name = "Database" Then
        If Not modBuildX_License.IsSubscriptionActive(False) Then Exit Sub
    End If
    modBuildX_OTM.ApplyBuildXNavTheme Sh.Name
    If Not modBuildX_AppMode.DevModeUI Then
        modBuildX_AppMode.ApplySheetAppView
    End If
End Sub

Private Sub Workbook_Deactivate()
    modBuildX_AppMode.DisableAppMode
End Sub

Private Sub Workbook_BeforeClose(Cancel As Boolean)
    Application.ScreenUpdating = False
    modBuildX_License.LockSheetsOnClose
    modBuildX_AppMode.DisableAppMode
    If Not Me.ReadOnly Then
        Application.DisplayAlerts = False
        Me.Save
        Application.DisplayAlerts = True
    End If
    Application.ScreenUpdating = True
End Sub
