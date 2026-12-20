"""
Refines frmLogin (StartUpPosition=1, 310x250, flat #CBD5E1 inputs, 28pt buttons),
bumps version to v3.0 across About Us, modBuildX_AppMode.bas, and frmLogin,
updates Activation author name to Mohammad Sohel Rana, and backs up to
Backups/BuildX_OTM_PRO_v2.5_Backup_2026-12-07.xlsm.
"""

import shutil
from pathlib import Path
import win32com.client


PRO_XLSM = Path("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm")
BACKUP_DIR = Path("Backups")
BACKUP_FILE = BACKUP_DIR / "BuildX_OTM_PRO_v2.5_Backup_2026-12-07.xlsm"
APP_BAS = Path("modBuildX_AppMode.bas")
TWB_CLS = Path("ThisWorkbook_Events.cls")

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


def rebuild_frm_login_v3(vb_proj):
    uf = None
    for comp in vb_proj.VBComponents:
        if comp.Name == "frmLogin":
            uf = comp
            break
    if uf is None:
        uf = vb_proj.VBComponents.Add(3)
        uf.Name = "frmLogin"
    else:
        d_old = uf.Designer
        for ctrl in list(d_old.Controls):
            d_old.Controls.Remove(ctrl.Name)
        if uf.CodeModule.CountOfLines > 0:
            uf.CodeModule.DeleteLines(1, uf.CodeModule.CountOfLines)

    uf.Properties("Caption").Value = "BuildX OTM PRO v3.0 — User Login"
    uf.Properties("StartUpPosition").Value = 1  # CenterOwner
    uf.Properties("Width").Value = 310
    uf.Properties("Height").Value = 250
    uf.Properties("BackColor").Value = rgb_to_bgr(ALABASTER)

    d = uf.Designer

    lbl_t = d.Controls.Add("Forms.Label.1", "lblTitle", True)
    lbl_t.Caption = "BuildX OTM PRO v3.0"
    lbl_t.Left, lbl_t.Top, lbl_t.Width, lbl_t.Height = 20, 14, 266, 22
    lbl_t.Font.Name, lbl_t.Font.Size, lbl_t.Font.Bold = "Segoe UI", 13, True
    lbl_t.ForeColor = rgb_to_bgr(DEEP_SLATE)
    lbl_t.BackStyle = 0

    lbl_s = d.Controls.Add("Forms.Label.1", "lblSub", True)
    lbl_s.Caption = "Sign in to access your workspace"
    lbl_s.Left, lbl_s.Top, lbl_s.Width, lbl_s.Height = 20, 36, 266, 16
    lbl_s.Font.Name, lbl_s.Font.Size = "Segoe UI", 8.5
    lbl_s.ForeColor = rgb_to_bgr(MUTED_SLATE)
    lbl_s.BackStyle = 0

    lbl_u = d.Controls.Add("Forms.Label.1", "lblUser", True)
    lbl_u.Caption = "Username"
    lbl_u.Left, lbl_u.Top, lbl_u.Width, lbl_u.Height = 20, 64, 266, 14
    lbl_u.Font.Name, lbl_u.Font.Size, lbl_u.Font.Bold = "Segoe UI", 8.5, True
    lbl_u.ForeColor = rgb_to_bgr(DEEP_SLATE)
    lbl_u.BackStyle = 0

    txt_u = d.Controls.Add("Forms.TextBox.1", "txtUser", True)
    txt_u.Left, txt_u.Top, txt_u.Width, txt_u.Height = 20, 80, 266, 24
    txt_u.Font.Name, txt_u.Font.Size = "Segoe UI", 10
    txt_u.BackColor = rgb_to_bgr(WHITE)
    txt_u.ForeColor = rgb_to_bgr(DEEP_SLATE)
    txt_u.BorderStyle = 1
    txt_u.BorderColor = rgb_to_bgr(SLATE_BORDER)
    txt_u.SpecialEffect = 0

    lbl_p = d.Controls.Add("Forms.Label.1", "lblPass", True)
    lbl_p.Caption = "Password"
    lbl_p.Left, lbl_p.Top, lbl_p.Width, lbl_p.Height = 20, 114, 266, 14
    lbl_p.Font.Name, lbl_p.Font.Size, lbl_p.Font.Bold = "Segoe UI", 8.5, True
    lbl_p.ForeColor = rgb_to_bgr(DEEP_SLATE)
    lbl_p.BackStyle = 0

    txt_p = d.Controls.Add("Forms.TextBox.1", "txtPass", True)
    txt_p.Left, txt_p.Top, txt_p.Width, txt_p.Height = 20, 130, 266, 24
    txt_p.Font.Name, txt_p.Font.Size = "Segoe UI", 10
    txt_p.PasswordChar = "•"
    txt_p.BackColor = rgb_to_bgr(WHITE)
    txt_p.ForeColor = rgb_to_bgr(DEEP_SLATE)
    txt_p.BorderStyle = 1
    txt_p.BorderColor = rgb_to_bgr(SLATE_BORDER)
    txt_p.SpecialEffect = 0

    btn_ok = d.Controls.Add("Forms.CommandButton.1", "cmdLogin", True)
    btn_ok.Caption = "Login"
    btn_ok.Left, btn_ok.Top, btn_ok.Width, btn_ok.Height = 20, 188, 128, 28
    btn_ok.Font.Name, btn_ok.Font.Size, btn_ok.Font.Bold = "Segoe UI", 9, True
    btn_ok.BackColor = rgb_to_bgr(BUILDX_ORANGE)
    btn_ok.ForeColor = rgb_to_bgr(WHITE)
    btn_ok.Default = True

    btn_ex = d.Controls.Add("Forms.CommandButton.1", "cmdExit", True)
    btn_ex.Caption = "Exit"
    btn_ex.Left, btn_ex.Top, btn_ex.Width, btn_ex.Height = 158, 188, 128, 28
    btn_ex.Font.Name, btn_ex.Font.Size, btn_ex.Font.Bold = "Segoe UI", 9, True
    btn_ex.BackColor = rgb_to_bgr(WHITE)
    btn_ex.ForeColor = rgb_to_bgr(DEEP_SLATE)
    btn_ex.Cancel = True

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
    If expectedUser = "" Then expectedUser = "admin"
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
    uf.CodeModule.AddFromString(login_code)


def main():
    BACKUP_DIR.mkdir(parents=True, exist_ok=True)
    if not BACKUP_FILE.exists():
        shutil.copy2(PRO_XLSM, BACKUP_FILE)
        print(f"[STEP 1] Backup created: {BACKUP_FILE}")
    else:
        print(f"[STEP 1] Untouched backup preserved: {BACKUP_FILE}")

    excel = None
    wb = None
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.EnableEvents = False

        wb = excel.Workbooks.Open(str(PRO_XLSM.resolve()))
        vb_proj = wb.VBProject

        # Update modBuildX_AppMode.bas & ThisWorkbook_Events.cls
        for comp in list(vb_proj.VBComponents):
            if comp.Name == "modBuildX_AppMode":
                vb_proj.VBComponents.Remove(comp)
        vb_proj.VBComponents.Import(str(APP_BAS.resolve()))

        twb_cm = vb_proj.VBComponents("ThisWorkbook").CodeModule
        if twb_cm.CountOfLines > 0:
            twb_cm.DeleteLines(1, twb_cm.CountOfLines)
        twb_cm.AddFromString(TWB_CLS.read_text(encoding="utf-8"))

        # Update About Us version -> Version 3.0 (Licensed)
        ws_about = wb.Worksheets("About Us")
        if ws_about.ProtectContents:
            ws_about.Unprotect("")
        ws_about.Range("B8").Value = "Version 3.0 (Licensed)"
        ws_about.Protect(
            Password="", DrawingObjects=True, Contents=True, Scenarios=True,
            AllowFiltering=False, AllowSorting=False,
        )

        # Update Activation author name -> Mohammad Sohel Rana
        ws_act = wb.Worksheets("Activation")
        if ws_act.ProtectContents:
            ws_act.Unprotect("")
        b15 = ws_act.Range("B15")
        new_txt = "Need a Subscription Key? Contact BuildX Engineering Ltd. | Mohammad Sohel Rana | WhatsApp: 01711-370852"
        if b15.Hyperlinks.Count > 0:
            b15.Hyperlinks(1).TextToDisplay = new_txt
        else:
            b15.Value = new_txt
        ws_act.Protect(
            Password="", DrawingObjects=True, Contents=True, Scenarios=True,
            AllowFiltering=False, AllowSorting=False,
        )

        # Rebuild frmLogin v3.0
        rebuild_frm_login_v3(vb_proj)

        # Restore clean Master state & hide tabs
        ws_act.Activate()
        ws_act.Range("A2").Select()
        wb.Worksheets("Dashboard").Visible = 2
        wb.Worksheets("Data Sheet").Visible = 2
        wb.Worksheets("Saved Tenders").Visible = 2
        excel.ActiveWindow.DisplayWorkbookTabs = False

        wb.Save()

        # Verify
        assert BACKUP_FILE.exists()
        assert ws_about.Range("B8").Value == "Version 3.0 (Licensed)"
        assert "Mohammad Sohel Rana" in str(ws_act.Range("B15").Value)
        uf_chk = vb_proj.VBComponents("frmLogin")
        assert int(uf_chk.Properties("StartUpPosition").Value) == 1
        assert int(uf_chk.Properties("Width").Value) == 310
        assert int(uf_chk.Properties("Height").Value) == 250
        assert uf_chk.Properties("Caption").Value == "BuildX OTM PRO v3.0 — User Login"
        print("[VERIFY] v3.0, frmLogin (CenterOwner, 310x250), Activation author & Backups/ verified.")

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
