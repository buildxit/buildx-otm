"""
Upgrades BuildX_OTM_Tender_Evaluation_PRO_250.xlsm from v3.2 to v3.3:
1. Backs up v3.2 to Backups/BuildX_OTM_PRO_v3.2_Backup_2026-12-07.xlsm
2. Sets default credentials in LicenseData!B10="buildx", B11="1234", B13=0 (UsernameChangedFlag),
   B14="" (BoundDeviceID)
3. Bumps version to v3.3 across About Us, modBuildX_AppMode.bas, frmLogin, and frmChangePass
4. Updates frmLogin fallback default to "buildx"
5. Updates frmChangePass for Device-Bound One-Time Username Change + Permanent Lock
"""

import shutil
from pathlib import Path
import win32com.client


PRO_XLSM = Path("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm")
BACKUP_DIR = Path("Backups")
BACKUP_FILE = BACKUP_DIR / "BuildX_OTM_PRO_v3.2_Backup_2026-12-07.xlsm"
APP_BAS = Path("modBuildX_AppMode.bas")

ALABASTER = "F8FAFC"
DEEP_SLATE = "0F172A"
MUTED_SLATE = "475569"
BUILDX_ORANGE = "FF5507"
WHITE = "FFFFFF"
SLATE_BORDER = "CBD5E1"


def rgb_to_bgr(hex_rgb: str) -> int:
    r = int(hex_rgb[0:2], 16)
    g = int(hex_rgb[2:4], 16)
    b = int(hex_rgb[4:6], 16)
    return r + (g << 8) + (b << 16)


def replace_module_in_place(vb_proj, mod_name: str, bas_path: Path):
    cm = vb_proj.VBComponents(mod_name).CodeModule
    if cm.CountOfLines > 0:
        cm.DeleteLines(1, cm.CountOfLines)
    lines = [
        ln for ln in bas_path.read_text(encoding="utf-8").splitlines()
        if not ln.startswith("Attribute VB_Name")
    ]
    cm.AddFromString("\n".join(lines))


def update_frm_login_v33(vb_proj):
    uf = vb_proj.VBComponents("frmLogin")
    d = uf.Designer
    uf.Properties("Caption").Value = "BuildX OTM PRO v3.3 — User Login"
    d.Controls("lblTitle").Caption = "BuildX OTM PRO v3.3"

    cm = uf.CodeModule
    if cm.CountOfLines > 0:
        cm.DeleteLines(1, cm.CountOfLines)
    login_code = """Option Explicit

Private Sub UserForm_Initialize()
    Me.txtUser.Text = ""
    Me.txtPass.Text = ""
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
"""
    cm.AddFromString(login_code)


def update_frm_changepass_v33(vb_proj):
    uf = vb_proj.VBComponents("frmChangePass")
    d = uf.Designer
    for ctrl in list(d.Controls):
        d.Controls.Remove(ctrl.Name)
    if uf.CodeModule.CountOfLines > 0:
        uf.CodeModule.DeleteLines(1, uf.CodeModule.CountOfLines)

    uf.Properties("Caption").Value = "BuildX OTM PRO v3.3 — Account & Password"
    uf.Properties("StartUpPosition").Value = 1
    uf.Properties("Width").Value = 320
    uf.Properties("Height").Value = 335
    uf.Properties("BackColor").Value = rgb_to_bgr(ALABASTER)

    lbl_t = d.Controls.Add("Forms.Label.1", "lblTitle", True)
    lbl_t.Caption = "Account & Password Settings"
    lbl_t.Left, lbl_t.Top, lbl_t.Width, lbl_t.Height = 20, 14, 276, 20
    lbl_t.Font.Name, lbl_t.Font.Size, lbl_t.Font.Bold = "Segoe UI", 12.5, True
    lbl_t.ForeColor = rgb_to_bgr(DEEP_SLATE)
    lbl_t.BackStyle = 0

    lbl_note = d.Controls.Add("Forms.Label.1", "lblUserNote", True)
    lbl_note.Caption = "Note: Username can be changed ONLY ONCE and will be permanently locked to this device afterward."
    lbl_note.Left, lbl_note.Top, lbl_note.Width, lbl_note.Height = 20, 38, 276, 26
    lbl_note.Font.Name, lbl_note.Font.Size = "Segoe UI", 8.0
    lbl_note.ForeColor = rgb_to_bgr(BUILDX_ORANGE)
    lbl_note.WordWrap = True
    lbl_note.BackStyle = 0

    lbl_nu = d.Controls.Add("Forms.Label.1", "lblNewUser", True)
    lbl_nu.Caption = "Username"
    lbl_nu.Left, lbl_nu.Top, lbl_nu.Width, lbl_nu.Height = 20, 70, 276, 14
    lbl_nu.Font.Name, lbl_nu.Font.Size, lbl_nu.Font.Bold = "Segoe UI", 8.5, True
    lbl_nu.ForeColor = rgb_to_bgr(DEEP_SLATE)
    lbl_nu.BackStyle = 0

    txt_nu = d.Controls.Add("Forms.TextBox.1", "txtNewUser", True)
    txt_nu.Left, txt_nu.Top, txt_nu.Width, txt_nu.Height = 20, 86, 276, 24
    txt_nu.Font.Name, txt_nu.Font.Size = "Segoe UI", 10
    txt_nu.BackColor = rgb_to_bgr(WHITE)
    txt_nu.ForeColor = rgb_to_bgr(DEEP_SLATE)
    txt_nu.BorderStyle = 1
    txt_nu.BorderColor = rgb_to_bgr(SLATE_BORDER)
    txt_nu.SpecialEffect = 0

    fields = [
        ("lblCur", "Current Password", "txtCurPass", 120),
        ("lblNP", "New Password", "txtNewPass", 168),
        ("lblCP", "Confirm New Password", "txtConfPass", 216),
    ]
    for l_name, l_cap, t_name, y in fields:
        lb = d.Controls.Add("Forms.Label.1", l_name, True)
        lb.Caption = l_cap
        lb.Left, lb.Top, lb.Width, lb.Height = 20, y, 276, 14
        lb.Font.Name, lb.Font.Size, lb.Font.Bold = "Segoe UI", 8.5, True
        lb.ForeColor = rgb_to_bgr(DEEP_SLATE)
        lb.BackStyle = 0

        tb = d.Controls.Add("Forms.TextBox.1", t_name, True)
        tb.Left, tb.Top, tb.Width, tb.Height = 20, y + 16, 276, 24
        tb.Font.Name, tb.Font.Size = "Segoe UI", 10
        tb.PasswordChar = "•"
        tb.BackColor = rgb_to_bgr(WHITE)
        tb.ForeColor = rgb_to_bgr(DEEP_SLATE)
        tb.BorderStyle = 1
        tb.BorderColor = rgb_to_bgr(SLATE_BORDER)
        tb.SpecialEffect = 0

    btn_save = d.Controls.Add("Forms.CommandButton.1", "cmdSave", True)
    btn_save.Caption = "Save Changes"
    btn_save.Left, btn_save.Top, btn_save.Width, btn_save.Height = 20, 268, 132, 28
    btn_save.Font.Name, btn_save.Font.Size, btn_save.Font.Bold = "Segoe UI", 9, True
    btn_save.BackColor = rgb_to_bgr(BUILDX_ORANGE)
    btn_save.ForeColor = rgb_to_bgr(WHITE)
    btn_save.Default = True

    btn_can = d.Controls.Add("Forms.CommandButton.1", "cmdCancel", True)
    btn_can.Caption = "Cancel"
    btn_can.Left, btn_can.Top, btn_can.Width, btn_can.Height = 164, 268, 132, 28
    btn_can.Font.Name, btn_can.Font.Size, btn_can.Font.Bold = "Segoe UI", 9, True
    btn_can.BackColor = rgb_to_bgr(WHITE)
    btn_can.ForeColor = rgb_to_bgr(DEEP_SLATE)
    btn_can.Cancel = True

    cp_code = """Option Explicit

Private Const REG_KEY As String = "HKCU\\Software\\BuildX\\OTM_PRO\\"
Private mIsLocked As Boolean
Private mCurUser As String
Private mCurDev As String

Private Function RegReadSafe(ByVal valName As String) As String
    On Error Resume Next
    RegReadSafe = CStr(CreateObject("WScript.Shell").RegRead(REG_KEY & valName))
    On Error GoTo 0
End Function

Private Sub RegWriteSafe(ByVal valName As String, ByVal valData As String)
    On Error Resume Next
    CreateObject("WScript.Shell").RegWrite REG_KEY & valName, valData, "REG_SZ"
    On Error GoTo 0
End Sub

Private Sub UserForm_Initialize()
    Dim wsLic As Worksheet
    Dim boundDev As String, regBound As String, regFlag As String, regUser As String
    Dim changedFlag As Long

    Set wsLic = ThisWorkbook.Worksheets("LicenseData")
    mCurDev = UCase$(Trim$(modBuildX_License.GetDeviceID()))
    mCurUser = Trim$(CStr(wsLic.Range("B10").Value))
    If mCurUser = "" Then mCurUser = "buildx"

    boundDev = UCase$(Trim$(CStr(wsLic.Range("B14").Value)))
    changedFlag = CLng(Val(wsLic.Range("B13").Value))

    ' Check Registry if sheet state is fresh on same PC
    regBound = UCase$(Trim$(RegReadSafe("BoundDeviceID")))
    regFlag = RegReadSafe("UsernameChangedFlag")
    regUser = Trim$(RegReadSafe("Username"))
    If boundDev = "" And regBound = mCurDev And Val(regFlag) = 1 Then
        boundDev = regBound
        changedFlag = 1
        If regUser <> "" Then mCurUser = regUser
    End If

    ' Device-binding rule: if BoundDeviceID belongs to a different PC, allow fresh 1-time setup
    If boundDev <> "" And boundDev <> mCurDev Then
        changedFlag = 0
    End If

    mIsLocked = (changedFlag = 1)

    If mIsLocked Then
        Me.lblUserNote.Caption = "Username: " & mCurUser & "  (Username permanently locked for this device)"
        Me.lblUserNote.ForeColor = RGB(21, 128, 61)
        Me.lblUserNote.Font.Bold = True
        Me.lblNewUser.Visible = False
        Me.txtNewUser.Visible = False
        Me.txtNewUser.Enabled = False
    Else
        Me.lblUserNote.Caption = "Note: Username can be changed ONLY ONCE and will be permanently locked to this device afterward."
        Me.lblUserNote.ForeColor = RGB(255, 85, 7)
        Me.lblUserNote.Font.Bold = False
        Me.lblNewUser.Visible = True
        Me.txtNewUser.Visible = True
        Me.txtNewUser.Enabled = True
        Me.txtNewUser.Text = mCurUser
    End If

    Me.txtCurPass.Text = ""
    Me.txtNewPass.Text = ""
    Me.txtConfPass.Text = ""
End Sub

Private Sub cmdSave_Click()
    Dim wsLic As Worksheet
    Dim curPass As String, newUser As String
    Dim resp As VbMsgBoxResult

    Set wsLic = ThisWorkbook.Worksheets("LicenseData")
    curPass = CStr(wsLic.Range("B11").Value)
    If curPass = "" Then curPass = "1234"

    If Me.txtCurPass.Text <> curPass Then
        MsgBox "Current password is incorrect.", vbExclamation, "Validation Error"
        Me.txtCurPass.SetFocus
        Exit Sub
    End If

    If Me.txtNewPass.Text = "" Then
        MsgBox "New password cannot be empty.", vbExclamation, "Validation Error"
        Me.txtNewPass.SetFocus
        Exit Sub
    End If

    If Me.txtNewPass.Text <> Me.txtConfPass.Text Then
        MsgBox "New password and confirmation do not match.", vbExclamation, "Validation Error"
        Me.txtConfPass.SetFocus
        Exit Sub
    End If

    If Not mIsLocked Then
        newUser = Trim$(Me.txtNewUser.Text)
        If newUser = "" Then
            MsgBox "Username cannot be empty.", vbExclamation, "Validation Error"
            Me.txtNewUser.SetFocus
            Exit Sub
        End If
        If LCase$(newUser) <> LCase$(mCurUser) Then
            resp = MsgBox("This username (" & newUser & ") will be permanently locked to this PC (" & _
                          mCurDev & ") and cannot be changed again. Continue?", _
                          vbQuestion + vbYesNo, "Confirm Permanent Username")
            If resp <> vbYes Then Exit Sub

            wsLic.Range("B10").NumberFormat = "@"
            wsLic.Range("B10").Value = newUser
            wsLic.Range("B13").Value = 1
            wsLic.Range("B14").Value = mCurDev
            RegWriteSafe "Username", newUser
            RegWriteSafe "UsernameChangedFlag", "1"
            RegWriteSafe "BoundDeviceID", mCurDev
        End If
    End If

    wsLic.Range("B11").NumberFormat = "@"
    wsLic.Range("B11").Value = Me.txtNewPass.Text
    If Not ThisWorkbook.ReadOnly Then ThisWorkbook.Save

    MsgBox "Credentials updated successfully!", vbInformation, "BuildX OTM PRO v3.3"
    Unload Me
End Sub

Private Sub cmdCancel_Click()
    Unload Me
End Sub
"""
    uf.CodeModule.AddFromString(cp_code)


def main():
    BACKUP_DIR.mkdir(parents=True, exist_ok=True)
    shutil.copy2(PRO_XLSM, BACKUP_FILE)
    print(f"[STEP 1] Backup saved: {BACKUP_FILE}")

    excel = None
    wb = None
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.EnableEvents = False

        wb = excel.Workbooks.Open(str(PRO_XLSM.resolve()))
        vb_proj = wb.VBProject

        # Update modBuildX_AppMode in-place (v3.3 caption)
        replace_module_in_place(vb_proj, "modBuildX_AppMode", APP_BAS)

        # Update About Us -> Version 3.3 (Licensed)
        ws_about = wb.Worksheets("About Us")
        if ws_about.ProtectContents:
            ws_about.Unprotect("")
        ws_about.Range("B8").Value = "Version 3.3 (Licensed)"
        ws_about.Protect(
            Password="", DrawingObjects=True, Contents=True, Scenarios=True,
            AllowFiltering=False, AllowSorting=False,
        )

        # Set default credentials & flags in LicenseData
        ws_lic = wb.Worksheets("LicenseData")
        ws_lic.Range("B10:B11").NumberFormat = "@"
        ws_lic.Range("A10").Value = "Username"
        ws_lic.Range("B10").Value = "buildx"
        ws_lic.Range("A11").Value = "Password"
        ws_lic.Range("B11").Value = "1234"
        ws_lic.Range("A13").Value = "UsernameChangedFlag"
        ws_lic.Range("B13").Value = 0
        ws_lic.Range("A14").Value = "BoundDeviceID"
        ws_lic.Range("B14").Value = ""

        # Update frmLogin & frmChangePass
        update_frm_login_v33(vb_proj)
        update_frm_changepass_v33(vb_proj)

        # Restore clean Master state & hide tabs/headings
        ws_act = wb.Worksheets("Activation")
        ws_act.Activate()
        ws_act.Range("A2").Select()
        wb.Worksheets("Dashboard").Visible = 2
        wb.Worksheets("Data Sheet").Visible = 2
        wb.Worksheets("Saved Tenders").Visible = 2
        excel.ActiveWindow.DisplayWorkbookTabs = False
        excel.ActiveWindow.DisplayHeadings = False

        wb.Save()

        # Verify
        assert BACKUP_FILE.exists()
        assert ws_about.Range("B8").Value == "Version 3.3 (Licensed)"
        assert ws_lic.Range("B10").Value == "buildx"
        assert str(ws_lic.Range("B11").Value) == "1234"
        assert ws_lic.Range("B13").Value == 0
        assert vb_proj.VBComponents("frmLogin").Properties("Caption").Value == "BuildX OTM PRO v3.3 — User Login"
        cp_cm = vb_proj.VBComponents("frmChangePass").CodeModule
        assert "Confirm Permanent Username" in cp_cm.Lines(1, cp_cm.CountOfLines)
        print("[VERIFY] v3.3 upgrade verified: buildx/1234 defaults, 1-time device-bound username lock, & Master state.")

    finally:
        if wb is not None:
            try:
                wb.Close(SaveChanges=False)
            except Exception:
                pass
        if excel is not None:
            try:
                excel.Quit()
            except Exception:
                pass


if __name__ == "__main__":
    main()
