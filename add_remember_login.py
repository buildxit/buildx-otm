import os
import pythoncom
import win32com.client

PROJECT_DIR = r"d:\BizDrive SOHEL\Business Documents\OTM Tender Evaluation\OTM Evaluation Project"
XLSM_PATH = os.path.join(PROJECT_DIR, "BuildX_OTM_Tender_Evaluation_PRO_250.xlsm")
SHEET_PW = "S@3700"

XL_SHEET_VISIBLE = -1
XL_SHEET_VERY_HIDDEN = 2
ERR_TOKENS = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!")

FRM_LOGIN_CODE = '''Option Explicit

Private Const SHEET_PW As String = "S@3700"

Private Sub UserForm_Initialize()
    Dim wsLic As Worksheet
    Dim remFlag As String, savedUser As String, savedPass As String

    On Error Resume Next
    Set wsLic = ThisWorkbook.Worksheets("LicenseData")
    remFlag = Trim$(CStr(wsLic.Range("B16").Value))
    savedUser = Trim$(CStr(wsLic.Range("B14").Value))
    savedPass = CStr(wsLic.Range("B15").Value)
    On Error GoTo 0

    If remFlag = "1" And savedUser <> "" And savedPass <> "" Then
        Me.txtUser.Text = savedUser
        Me.txtPass.Text = savedPass
        Me.chkRemember.Value = True
    Else
        Me.txtUser.Text = ""
        Me.txtPass.Text = ""
        Me.chkRemember.Value = True
    End If
End Sub

Private Sub cmdLogin_Click()
    Dim wsLic As Worksheet
    Dim expectedUser As String, expectedPass As String

    Set wsLic = ThisWorkbook.Worksheets("LicenseData")
    expectedUser = LCase$(Trim$(CStr(wsLic.Range("B10").Value)))
    expectedPass = CStr(wsLic.Range("B11").Value)
    If expectedUser = "" Then expectedUser = "buildx"
    If expectedPass = "" Then expectedPass = "1234"

    If LCase$(Trim$(Me.txtUser.Text)) = expectedUser And Me.txtPass.Text = expectedPass Then
        On Error Resume Next
        If wsLic.ProtectContents Then wsLic.Unprotect Password:=SHEET_PW
        If wsLic.ProtectContents Then wsLic.Unprotect
        If Me.chkRemember.Value = True Then
            wsLic.Range("B14").Value = Trim$(Me.txtUser.Text)
            wsLic.Range("B15").Value = Me.txtPass.Text
            wsLic.Range("B16").Value = "1"
        Else
            wsLic.Range("B14:B16").ClearContents
        End If
        wsLic.Protect Password:=SHEET_PW, DrawingObjects:=True, Contents:=True, Scenarios:=True, _
                      UserInterfaceOnly:=True, AllowFiltering:=False, AllowSorting:=False
        On Error GoTo 0

        modBuildX_AppMode.IsLoggedIn = True
        Unload Me
    Else
        MsgBox "Invalid username or password. Please try again.", vbExclamation, "Login Failed"
        Me.txtPass.Text = ""
        Me.txtPass.SetFocus
    End If
End Sub

Private Sub cmdExit_Click()
    modBuildX_AppMode.IsLoggedIn = False
    Unload Me
End Sub

Private Sub UserForm_QueryClose(Cancel As Integer, CloseMode As Integer)
    If CloseMode = vbFormControlMenu Then
        modBuildX_AppMode.IsLoggedIn = False
    End If
End Sub
'''


def scan_sheet_errors(ws, max_r: int, max_c: int) -> list:
    found = []
    for r in range(1, max_r + 1):
        for c in range(1, max_c + 1):
            t = str(ws.Cells(r, c).Text)
            if t in ERR_TOKENS or (t.startswith("#") and t != "###"):
                found.append((ws.Name, r, c, t))
    return found


def main() -> None:
    pythoncom.CoInitialize()
    excel = None
    wb = None
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.EnableEvents = False

        wb = excel.Workbooks.Open(XLSM_PATH)
        uf = wb.VBProject.VBComponents("frmLogin")
        designer = uf.Designer

        # Remove existing chkRemember if present, then add cleanly in the 154..188 gap
        for ctrl in list(designer.Controls):
            if ctrl.Name == "chkRemember":
                designer.Controls.Remove("chkRemember")
                break

        chk = designer.Controls.Add("Forms.CheckBox.1", "chkRemember", True)
        chk.Caption = "Remember Username & Password"
        chk.Left = 20.0
        chk.Top = 160.0
        chk.Width = 266.0
        chk.Height = 18.0
        chk.BackStyle = 0
        chk.Value = True
        chk.Font.Name = "Segoe UI"
        chk.Font.Size = 9

        cm = uf.CodeModule
        if cm.CountOfLines > 0:
            cm.DeleteLines(1, cm.CountOfLines)
        cm.AddFromString(FRM_LOGIN_CODE)
        print(f"Updated frmLogin: added chkRemember and {cm.CountOfLines} lines of VBA code.")

        # Reset LicenseData B12=0, B13=0, B14:B16 cleared, S@3700 protected
        ws_lic = wb.Worksheets("LicenseData")
        if ws_lic.ProtectContents:
            ws_lic.Unprotect(SHEET_PW)
        ws_lic.Range("B10").Value = "buildx"
        ws_lic.Range("B11").Value = "1234"
        ws_lic.Range("B12").Value = 0
        ws_lic.Range("B13").Value = 0
        ws_lic.Range("B14:B16").ClearContents
        ws_lic.Protect(SHEET_PW, True, True, True, False, False, False, False, False, False, False, False, False, False, True, False)
        ws_lic.Visible = XL_SHEET_VERY_HIDDEN

        excel.CalculateFull()
        errs = []
        for sname, mr, mc in [
            ("Data Sheet", 260, 12), ("Dashboard", 42, 8), ("Saved Tenders", 110, 8),
            ("Activation", 40, 10), ("About Us", 40, 12), ("LicenseData", 25, 4),
        ]:
            errs.extend(scan_sheet_errors(wb.Worksheets(sname), mr, mc))
        if errs:
            raise RuntimeError(f"Formula errors detected: {errs[:5]}")
        print("Formula error scan: 0 errors across all 6 sheets.")

        # Clean Master state
        wb.Worksheets("Activation").Visible = XL_SHEET_VISIBLE
        wb.Worksheets("About Us").Visible = XL_SHEET_VISIBLE
        wb.Worksheets("Dashboard").Visible = XL_SHEET_VERY_HIDDEN
        wb.Worksheets("Data Sheet").Visible = XL_SHEET_VERY_HIDDEN
        wb.Worksheets("Saved Tenders").Visible = XL_SHEET_VERY_HIDDEN
        wb.Worksheets("Activation").Activate()

        win = excel.ActiveWindow
        win.DisplayWorkbookTabs = False
        win.DisplayHeadings = False

        wb.Save()
        print(
            "Clean Master state saved:",
            f"B10={ws_lic.Range('B10').Value!r}",
            f"B12={ws_lic.Range('B12').Value!r}",
            f"B13={ws_lic.Range('B13').Value!r}",
            f"B14:B16={ws_lic.Range('B14:B16').Value!r}",
            f"Activation={wb.Worksheets('Activation').Visible}",
            f"AboutUs={wb.Worksheets('About Us').Visible}",
            f"Dashboard={wb.Worksheets('Dashboard').Visible}",
            f"DataSheet={wb.Worksheets('Data Sheet').Visible}",
            f"SavedTenders={wb.Worksheets('Saved Tenders').Visible}",
            f"LicenseData={ws_lic.Visible}",
        )
    finally:
        if wb is not None:
            wb.Close(SaveChanges=False)
        if excel is not None:
            excel.Quit()
        pythoncom.CoUninitialize()


if __name__ == "__main__":
    main()
