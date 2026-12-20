"""
Upgrades BuildX_OTM_Tender_Evaluation_PRO_250.xlsm from v3.0 to v3.1:
1. Backs up v3.0 to Backups/BuildX_OTM_PRO_v3.0_Backup_2026-12-07.xlsm
2. Bumps version to v3.1 across About Us, modBuildX_AppMode.bas, and frmLogin
3. Updates frmChangePass in-place to lock Username (read-only label from LicenseData!B10)
   and allow changing Password only (LicenseData!B11, auto-saved).
"""

import shutil
from pathlib import Path
import win32com.client


PRO_XLSM = Path("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm")
BACKUP_DIR = Path("Backups")
BACKUP_FILE = BACKUP_DIR / "BuildX_OTM_PRO_v3.0_Backup_2026-12-07.xlsm"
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


def update_frm_login_v31(vb_proj):
    uf = vb_proj.VBComponents("frmLogin")
    d = uf.Designer
    uf.Properties("Caption").Value = "BuildX OTM PRO v3.1 — User Login"
    d.Controls("lblTitle").Caption = "BuildX OTM PRO v3.1"


def update_frm_changepass_v31(vb_proj):
    uf = vb_proj.VBComponents("frmChangePass")
    d = uf.Designer
    for ctrl in list(d.Controls):
        d.Controls.Remove(ctrl.Name)
    if uf.CodeModule.CountOfLines > 0:
        uf.CodeModule.DeleteLines(1, uf.CodeModule.CountOfLines)

    uf.Properties("Caption").Value = "BuildX OTM PRO v3.1 — Change Password"
    uf.Properties("StartUpPosition").Value = 1
    uf.Properties("Width").Value = 310
    uf.Properties("Height").Value = 265
    uf.Properties("BackColor").Value = rgb_to_bgr(ALABASTER)

    lbl_t = d.Controls.Add("Forms.Label.1", "lblTitle", True)
    lbl_t.Caption = "Change Password"
    lbl_t.Left, lbl_t.Top, lbl_t.Width, lbl_t.Height = 20, 14, 266, 20
    lbl_t.Font.Name, lbl_t.Font.Size, lbl_t.Font.Bold = "Segoe UI", 12.5, True
    lbl_t.ForeColor = rgb_to_bgr(DEEP_SLATE)
    lbl_t.BackStyle = 0

    lbl_u = d.Controls.Add("Forms.Label.1", "lblLockedUser", True)
    lbl_u.Caption = "Username: admin"
    lbl_u.Left, lbl_u.Top, lbl_u.Width, lbl_u.Height = 20, 38, 266, 16
    lbl_u.Font.Name, lbl_u.Font.Size, lbl_u.Font.Bold = "Segoe UI", 9.5, True
    lbl_u.ForeColor = rgb_to_bgr(BUILDX_ORANGE)
    lbl_u.BackStyle = 0

    fields = [
        ("lblCur", "Current Password", "txtCurPass", 64),
        ("lblNP", "New Password", "txtNewPass", 112),
        ("lblCP", "Confirm New Password", "txtConfPass", 160),
    ]
    for l_name, l_cap, t_name, y in fields:
        lb = d.Controls.Add("Forms.Label.1", l_name, True)
        lb.Caption = l_cap
        lb.Left, lb.Top, lb.Width, lb.Height = 20, y, 266, 14
        lb.Font.Name, lb.Font.Size, lb.Font.Bold = "Segoe UI", 8.5, True
        lb.ForeColor = rgb_to_bgr(DEEP_SLATE)
        lb.BackStyle = 0

        tb = d.Controls.Add("Forms.TextBox.1", t_name, True)
        tb.Left, tb.Top, tb.Width, tb.Height = 20, y + 16, 266, 24
        tb.Font.Name, tb.Font.Size = "Segoe UI", 10
        tb.PasswordChar = "•"
        tb.BackColor = rgb_to_bgr(WHITE)
        tb.ForeColor = rgb_to_bgr(DEEP_SLATE)
        tb.BorderStyle = 1
        tb.BorderColor = rgb_to_bgr(SLATE_BORDER)
        tb.SpecialEffect = 0

    btn_save = d.Controls.Add("Forms.CommandButton.1", "cmdSave", True)
    btn_save.Caption = "Save Password"
    btn_save.Left, btn_save.Top, btn_save.Width, btn_save.Height = 20, 206, 128, 28
    btn_save.Font.Name, btn_save.Font.Size, btn_save.Font.Bold = "Segoe UI", 9, True
    btn_save.BackColor = rgb_to_bgr(BUILDX_ORANGE)
    btn_save.ForeColor = rgb_to_bgr(WHITE)
    btn_save.Default = True

    btn_can = d.Controls.Add("Forms.CommandButton.1", "cmdCancel", True)
    btn_can.Caption = "Cancel"
    btn_can.Left, btn_can.Top, btn_can.Width, btn_can.Height = 158, 206, 128, 28
    btn_can.Font.Name, btn_can.Font.Size, btn_can.Font.Bold = "Segoe UI", 9, True
    btn_can.BackColor = rgb_to_bgr(WHITE)
    btn_can.ForeColor = rgb_to_bgr(DEEP_SLATE)
    btn_can.Cancel = True

    cp_code = """Option Explicit

Private Sub UserForm_Initialize()
    Dim wsLic As Worksheet
    Dim lockedUser As String
    Set wsLic = ThisWorkbook.Worksheets("LicenseData")
    lockedUser = Trim$(CStr(wsLic.Range("B10").Value))
    If lockedUser = "" Then lockedUser = "admin"
    Me.lblLockedUser.Caption = "Username: " & lockedUser & "  (Locked)"
    Me.txtCurPass.Text = ""
    Me.txtNewPass.Text = ""
    Me.txtConfPass.Text = ""
End Sub

Private Sub cmdSave_Click()
    Dim wsLic As Worksheet
    Dim curPass As String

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

    wsLic.Range("B11").NumberFormat = "@"
    wsLic.Range("B11").Value = Me.txtNewPass.Text
    If Not ThisWorkbook.ReadOnly Then ThisWorkbook.Save

    MsgBox "Password updated successfully!", vbInformation, "BuildX OTM PRO v3.1"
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

        # Update modBuildX_AppMode in-place (avoids VBA project reset)
        app_cm = vb_proj.VBComponents("modBuildX_AppMode").CodeModule
        if app_cm.CountOfLines > 0:
            app_cm.DeleteLines(1, app_cm.CountOfLines)
        app_lines = [
            ln for ln in APP_BAS.read_text(encoding="utf-8").splitlines()
            if not ln.startswith("Attribute VB_Name")
        ]
        app_cm.AddFromString("\n".join(app_lines))

        # Update About Us -> Version 3.1 (Licensed)
        ws_about = wb.Worksheets("About Us")
        if ws_about.ProtectContents:
            ws_about.Unprotect("")
        ws_about.Range("B8").Value = "Version 3.1 (Licensed)"
        ws_about.Protect(
            Password="", DrawingObjects=True, Contents=True, Scenarios=True,
            AllowFiltering=False, AllowSorting=False,
        )

        # Update frmLogin & frmChangePass
        update_frm_login_v31(vb_proj)
        update_frm_changepass_v31(vb_proj)

        # Restore clean Master state & hide tabs
        ws_act = wb.Worksheets("Activation")
        ws_act.Activate()
        ws_act.Range("A2").Select()
        wb.Worksheets("Dashboard").Visible = 2
        wb.Worksheets("Data Sheet").Visible = 2
        wb.Worksheets("Saved Tenders").Visible = 2
        excel.ActiveWindow.DisplayWorkbookTabs = False
        excel.ActiveWindow.DisplayHeadings = False

        wb.Save()

        # Verification
        assert BACKUP_FILE.exists()
        assert ws_about.Range("B8").Value == "Version 3.1 (Licensed)"
        assert vb_proj.VBComponents("frmLogin").Properties("Caption").Value == "BuildX OTM PRO v3.1 — User Login"
        cp_mod = vb_proj.VBComponents("frmChangePass").CodeModule
        cp_src = cp_mod.Lines(1, cp_mod.CountOfLines)
        assert "B10" in cp_src and "B11" in cp_src
        assert "Range(\"B10\").Value =" not in cp_src
        print("[VERIFY] v3.1 upgrade verified: locked username in frmChangePass, password-only update, & Master state.")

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
