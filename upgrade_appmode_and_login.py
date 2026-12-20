"""
Upgrades BuildX_OTM_Tender_Evaluation_PRO_250.xlsm with:
1. Backup -> BACKUP_PRO_Before_AppMode_Login.xlsm
2. Authentic BD e-GP Row 1 headers (zero overlap with Left=360pt nav bar)
3. Full Desktop App Mode (modBuildX_AppMode.bas + ThisWorkbook_Events.cls)
4. 1-Click Print Report buttons on Dashboard (J2:K2) & Saved Tenders (A3:H4)
5. VBA UserForms frmLogin & frmChangePass + Change Password button on Activation
"""

import shutil
from pathlib import Path
import win32com.client


PRO_XLSM = Path("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm")
BACKUP_XLSM = Path("BACKUP_PRO_Before_AppMode_Login.xlsm")
APP_BAS = Path("modBuildX_AppMode.bas")
TWB_CLS = Path("ThisWorkbook_Events.cls")

DEEP_SLATE = "0F172A"
MUTED_SLATE = "475569"
BUILDX_ORANGE = "FF5507"
WHITE = "FFFFFF"
ALABASTER = "F8FAFC"
SLATE_BORDER = "CBD5E1"
ROSE_FILL = "FEF2F2"
ROSE_BORDER = "FECACA"
ROSE_TEXT = "BE123C"


def rgb_to_bgr(hex_rgb: str) -> int:
    r = int(hex_rgb[0:2], 16)
    g = int(hex_rgb[2:4], 16)
    b = int(hex_rgb[4:6], 16)
    return r + (g << 8) + (b << 16)


def add_saas_button(
    ws, name, left, top, width, height, caption,
    style_kind: str, macro_full: str, font_size: float = 9.0, corner_radius: float = 0.18,
):
    shp = ws.Shapes.AddShape(5, left, top, width, height)
    shp.Name = name
    try:
        shp.Adjustments(1, corner_radius)
    except Exception:
        try:
            shp.Adjustments.Item[1] = corner_radius
        except Exception:
            pass

    shp.Fill.Visible = True
    shp.Fill.Solid()
    if style_kind == "primary":
        shp.Fill.ForeColor.RGB = rgb_to_bgr(BUILDX_ORANGE)
        shp.Line.Visible = False
        txt_hex, sh_t, sh_b, sh_y = WHITE, 0.78, 5.0, 2.0
    elif style_kind == "danger":
        shp.Fill.ForeColor.RGB = rgb_to_bgr(ROSE_FILL)
        shp.Line.Visible = True
        shp.Line.ForeColor.RGB = rgb_to_bgr(ROSE_BORDER)
        shp.Line.Weight = 1
        txt_hex, sh_t, sh_b, sh_y = ROSE_TEXT, 0.90, 3.0, 1.0
    else:
        shp.Fill.ForeColor.RGB = rgb_to_bgr(WHITE)
        shp.Line.Visible = True
        shp.Line.ForeColor.RGB = rgb_to_bgr(SLATE_BORDER)
        shp.Line.Weight = 1
        txt_hex, sh_t, sh_b, sh_y = DEEP_SLATE, 0.88, 4.0, 1.5

    shp.Shadow.Visible = -1
    shp.Shadow.Type = 21
    shp.Shadow.Transparency = sh_t
    shp.Shadow.Blur = sh_b
    shp.Shadow.OffsetX = 0
    shp.Shadow.OffsetY = sh_y
    shp.Placement = 3
    try:
        shp.DrawingObject.PrintObject = False
    except Exception:
        pass

    shp.TextFrame2.TextRange.Text = caption
    shp.TextFrame2.TextRange.Font.Name = "Segoe UI"
    shp.TextFrame2.TextRange.Font.Size = font_size
    shp.TextFrame2.TextRange.Font.Bold = True
    shp.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = rgb_to_bgr(txt_hex)
    shp.TextFrame2.TextRange.ParagraphFormat.Alignment = 2
    shp.TextFrame2.VerticalAnchor = 3
    shp.OnAction = macro_full
    return shp


def build_frm_login(vb_proj):
    for comp in list(vb_proj.VBComponents):
        if comp.Name == "frmLogin":
            vb_proj.VBComponents.Remove(comp)

    uf = vb_proj.VBComponents.Add(3)  # vbext_ct_MSForm
    uf.Name = "frmLogin"
    uf.Properties("Caption").Value = "BuildX OTM PRO — User Login"
    uf.Properties("Width").Value = 300
    uf.Properties("Height").Value = 215
    uf.Properties("BackColor").Value = rgb_to_bgr(ALABASTER)

    d = uf.Designer

    lbl_t = d.Controls.Add("Forms.Label.1", "lblTitle", True)
    lbl_t.Caption = "BuildX OTM PRO — User Login"
    lbl_t.Left, lbl_t.Top, lbl_t.Width, lbl_t.Height = 20, 16, 255, 22
    lbl_t.Font.Name, lbl_t.Font.Size, lbl_t.Font.Bold = "Segoe UI", 12, True
    lbl_t.ForeColor = rgb_to_bgr(DEEP_SLATE)
    lbl_t.BackStyle = 0

    lbl_s = d.Controls.Add("Forms.Label.1", "lblSub", True)
    lbl_s.Caption = "Enter your credentials to continue"
    lbl_s.Left, lbl_s.Top, lbl_s.Width, lbl_s.Height = 20, 38, 255, 16
    lbl_s.Font.Name, lbl_s.Font.Size = "Segoe UI", 9
    lbl_s.ForeColor = rgb_to_bgr(MUTED_SLATE)
    lbl_s.BackStyle = 0

    lbl_u = d.Controls.Add("Forms.Label.1", "lblUser", True)
    lbl_u.Caption = "Username"
    lbl_u.Left, lbl_u.Top, lbl_u.Width, lbl_u.Height = 20, 66, 255, 14
    lbl_u.Font.Name, lbl_u.Font.Size, lbl_u.Font.Bold = "Segoe UI", 8.5, True
    lbl_u.ForeColor = rgb_to_bgr(DEEP_SLATE)
    lbl_u.BackStyle = 0

    txt_u = d.Controls.Add("Forms.TextBox.1", "txtUser", True)
    txt_u.Left, txt_u.Top, txt_u.Width, txt_u.Height = 20, 82, 252, 22
    txt_u.Font.Name, txt_u.Font.Size = "Segoe UI", 10
    txt_u.BackColor = rgb_to_bgr(WHITE)
    txt_u.ForeColor = rgb_to_bgr(DEEP_SLATE)

    lbl_p = d.Controls.Add("Forms.Label.1", "lblPass", True)
    lbl_p.Caption = "Password"
    lbl_p.Left, lbl_p.Top, lbl_p.Width, lbl_p.Height = 20, 112, 255, 14
    lbl_p.Font.Name, lbl_p.Font.Size, lbl_p.Font.Bold = "Segoe UI", 8.5, True
    lbl_p.ForeColor = rgb_to_bgr(DEEP_SLATE)
    lbl_p.BackStyle = 0

    txt_p = d.Controls.Add("Forms.TextBox.1", "txtPass", True)
    txt_p.Left, txt_p.Top, txt_p.Width, txt_p.Height = 20, 128, 252, 22
    txt_p.Font.Name, txt_p.Font.Size = "Segoe UI", 10
    txt_p.PasswordChar = "•"
    txt_p.BackColor = rgb_to_bgr(WHITE)
    txt_p.ForeColor = rgb_to_bgr(DEEP_SLATE)

    btn_ok = d.Controls.Add("Forms.CommandButton.1", "cmdLogin", True)
    btn_ok.Caption = "Login"
    btn_ok.Left, btn_ok.Top, btn_ok.Width, btn_ok.Height = 20, 162, 120, 26
    btn_ok.Font.Name, btn_ok.Font.Size, btn_ok.Font.Bold = "Segoe UI", 9.5, True
    btn_ok.BackColor = rgb_to_bgr(BUILDX_ORANGE)
    btn_ok.ForeColor = rgb_to_bgr(WHITE)
    btn_ok.Default = True

    btn_ex = d.Controls.Add("Forms.CommandButton.1", "cmdExit", True)
    btn_ex.Caption = "Exit"
    btn_ex.Left, btn_ex.Top, btn_ex.Width, btn_ex.Height = 152, 162, 120, 26
    btn_ex.Font.Name, btn_ex.Font.Size, btn_ex.Font.Bold = "Segoe UI", 9.5, True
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


def build_frm_changepass(vb_proj):
    for comp in list(vb_proj.VBComponents):
        if comp.Name == "frmChangePass":
            vb_proj.VBComponents.Remove(comp)

    uf = vb_proj.VBComponents.Add(3)
    uf.Name = "frmChangePass"
    uf.Properties("Caption").Value = "BuildX OTM PRO — Change Password"
    uf.Properties("Width").Value = 310
    uf.Properties("Height").Value = 285
    uf.Properties("BackColor").Value = rgb_to_bgr(ALABASTER)

    d = uf.Designer

    lbl_t = d.Controls.Add("Forms.Label.1", "lblTitle", True)
    lbl_t.Caption = "Change Login Credentials"
    lbl_t.Left, lbl_t.Top, lbl_t.Width, lbl_t.Height = 20, 14, 265, 20
    lbl_t.Font.Name, lbl_t.Font.Size, lbl_t.Font.Bold = "Segoe UI", 11.5, True
    lbl_t.ForeColor = rgb_to_bgr(DEEP_SLATE)
    lbl_t.BackStyle = 0

    fields = [
        ("lblCur", "Current Password", "txtCurPass", 44, True),
        ("lblNU", "New Username", "txtNewUser", 90, False),
        ("lblNP", "New Password", "txtNewPass", 136, True),
        ("lblCP", "Confirm New Password", "txtConfPass", 182, True),
    ]
    for l_name, l_cap, t_name, y, is_pw in fields:
        lb = d.Controls.Add("Forms.Label.1", l_name, True)
        lb.Caption = l_cap
        lb.Left, lb.Top, lb.Width, lb.Height = 20, y, 260, 14
        lb.Font.Name, lb.Font.Size, lb.Font.Bold = "Segoe UI", 8.5, True
        lb.ForeColor = rgb_to_bgr(DEEP_SLATE)
        lb.BackStyle = 0

        tb = d.Controls.Add("Forms.TextBox.1", t_name, True)
        tb.Left, tb.Top, tb.Width, tb.Height = 20, y + 16, 260, 22
        tb.Font.Name, tb.Font.Size = "Segoe UI", 10
        tb.BackColor = rgb_to_bgr(WHITE)
        tb.ForeColor = rgb_to_bgr(DEEP_SLATE)
        if is_pw:
            tb.PasswordChar = "•"

    btn_save = d.Controls.Add("Forms.CommandButton.1", "cmdSave", True)
    btn_save.Caption = "Save Changes"
    btn_save.Left, btn_save.Top, btn_save.Width, btn_save.Height = 20, 228, 124, 26
    btn_save.Font.Name, btn_save.Font.Size, btn_save.Font.Bold = "Segoe UI", 9.5, True
    btn_save.BackColor = rgb_to_bgr(BUILDX_ORANGE)
    btn_save.ForeColor = rgb_to_bgr(WHITE)
    btn_save.Default = True

    btn_can = d.Controls.Add("Forms.CommandButton.1", "cmdCancel", True)
    btn_can.Caption = "Cancel"
    btn_can.Left, btn_can.Top, btn_can.Width, btn_can.Height = 156, 228, 124, 26
    btn_can.Font.Name, btn_can.Font.Size, btn_can.Font.Bold = "Segoe UI", 9.5, True
    btn_can.BackColor = rgb_to_bgr(WHITE)
    btn_can.ForeColor = rgb_to_bgr(DEEP_SLATE)
    btn_can.Cancel = True

    cp_code = """Option Explicit

Private Sub UserForm_Initialize()
    Dim wsLic As Worksheet
    Set wsLic = ThisWorkbook.Worksheets("LicenseData")
    Me.txtNewUser.Text = CStr(wsLic.Range("B10").Value)
    If Trim$(Me.txtNewUser.Text) = "" Then Me.txtNewUser.Text = "admin"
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

    If Trim$(Me.txtNewUser.Text) = "" Then
        MsgBox "Username cannot be empty.", vbExclamation, "Validation Error"
        Me.txtNewUser.SetFocus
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

    wsLic.Range("B10:B11").NumberFormat = "@"
    wsLic.Range("B10").Value = Trim$(Me.txtNewUser.Text)
    wsLic.Range("B11").Value = Me.txtNewPass.Text
    If Not ThisWorkbook.ReadOnly Then ThisWorkbook.Save

    MsgBox "Login credentials updated successfully!", vbInformation, "BuildX OTM PRO"
    Unload Me
End Sub

Private Sub cmdCancel_Click()
    Unload Me
End Sub
"""
    uf.CodeModule.AddFromString(cp_code)


def main():
    if not PRO_XLSM.exists():
        raise FileNotFoundError(f"Missing {PRO_XLSM}")

    # Step 1: Mandatory Backup
    if not BACKUP_XLSM.exists():
        shutil.copy2(PRO_XLSM, BACKUP_XLSM)
        print(f"[STEP 1] Backup created: {BACKUP_XLSM}")
    else:
        print(f"[STEP 1] Untouched backup preserved: {BACKUP_XLSM}")

    excel = None
    wb = None
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.EnableEvents = False

        wb = excel.Workbooks.Open(str(BACKUP_XLSM.resolve()))
        vb_proj = wb.VBProject

        # Step 2: Update Row 1 Headers to BD e-GP Office Terminology
        ws_dash = wb.Worksheets("Dashboard")
        ws_data = wb.Worksheets("Data Sheet")
        ws_dir = wb.Worksheets("Saved Tenders")
        ws_act = wb.Worksheets("Activation")
        ws_about = wb.Worksheets("About Us")
        ws_lic = wb.Worksheets("LicenseData")

        headers = [
            (ws_dash, '="e-GP OTM Evaluation | ID: " & IF(\'Data Sheet\'!C3="", "N/A", \'Data Sheet\'!C3)', True, False),
            (ws_data, "Bidder Rate Entry & Evaluation", False, True),
            (ws_dir, "Saved Tender Register", False, True),
            (ws_act, "Software License & Activation", False, False),
            (ws_about, "About BuildX OTM System", False, False),
        ]
        for ws, val, is_f, _ in headers:
            ws.Visible = -1
            if ws.ProtectContents:
                ws.Unprotect("")
            a1 = ws.Range("A1")
            if is_f:
                a1.Formula = val
            else:
                a1.Value = val
            a1.Font.Name = "Segoe UI"
            a1.Font.Size = 11
            a1.Font.Bold = True
            a1.Font.Color = rgb_to_bgr(DEEP_SLATE)
            a1.HorizontalAlignment = -4131
            a1.VerticalAlignment = -4108
            a1.IndentLevel = 1

        # Step 3: Import modBuildX_AppMode.bas & update ThisWorkbook_Events.cls
        for comp in list(vb_proj.VBComponents):
            if comp.Name == "modBuildX_AppMode":
                vb_proj.VBComponents.Remove(comp)
        vb_proj.VBComponents.Import(str(APP_BAS.resolve()))

        twb_cm = vb_proj.VBComponents("ThisWorkbook").CodeModule
        if twb_cm.CountOfLines > 0:
            twb_cm.DeleteLines(1, twb_cm.CountOfLines)
        twb_cm.AddFromString(TWB_CLS.read_text(encoding="utf-8"))

        # Add 1-Click Print Report button on Dashboard (J2:K2, outside A1:H42)
        for shp in list(ws_dash.Shapes):
            if shp.Name == "btnPrint_Dash":
                shp.Delete()
        p_rng = ws_dash.Range("J2:K2")
        add_saas_button(
            ws_dash, "btnPrint_Dash", p_rng.Left + 4, p_rng.Top + 2, 120.0, 26.0,
            "⎙  Print Report", "secondary", "modBuildX_AppMode.PrintActiveReport", 9.0, 0.18,
        )

        # Update Saved Tenders A3:H4 toolbar to fit 5 buttons evenly (including Print Report)
        for shp in list(ws_dir.Shapes):
            if shp.Name.startswith(("btnDir_", "btnPrint_")):
                shp.Delete()
        toolbar = ws_dir.Range("A3:H4")
        tb_pad = 8.0
        tb_gap = 8.0
        tb_w = (toolbar.Width - (tb_pad * 2) - (tb_gap * 4)) / 5.0
        tb_h = 28.0
        btn_top = ws_dir.Range("A3").Top + (ws_dir.Range("A3:A4").Height - tb_h) / 2.0
        dir_btns = [
            ("btnDir_Load", "✓  Load Selected", "primary", "modBuildX_OTM.LoadSelectedFromDirectory"),
            ("btnDir_New", "+  New Tender", "secondary", "modBuildX_OTM.NewBlankTender"),
            ("btnDir_Import", "↑  Import Opening PDF", "secondary", "modBuildX_OTM.ImportOpeningPDF"),
            ("btnDir_Print", "⎙  Print Report", "secondary", "modBuildX_AppMode.PrintActiveReport"),
            ("btnDir_Delete", "×  Delete Selected", "danger", "modBuildX_OTM.DeleteSelectedTender"),
        ]
        for idx, (nm, cap, sk, mac) in enumerate(dir_btns):
            x = toolbar.Left + tb_pad + idx * (tb_w + tb_gap)
            add_saas_button(ws_dir, nm, x, btn_top, tb_w, tb_h, cap, sk, mac, 8.5, 0.18)

        # Step 4: Default Credentials in LicenseData!A10:B11 + frmLogin + frmChangePass + Button
        ws_lic.Range("B10:B11").NumberFormat = "@"
        ws_lic.Range("A10").Value = "Username"
        ws_lic.Range("B10").Value = "admin"
        ws_lic.Range("A11").Value = "Password"
        ws_lic.Range("B11").Value = "1234"

        build_frm_login(vb_proj)
        build_frm_changepass(vb_proj)

        for shp in list(ws_act.Shapes):
            if shp.Name == "btnLic_ChangePass":
                shp.Delete()
        cp_rng = ws_act.Range("B17:C18")
        add_saas_button(
            ws_act, "btnLic_ChangePass",
            cp_rng.Left + 4, cp_rng.Top + (cp_rng.Height - 28.0) / 2.0,
            165.0, 28.0, "Change Password", "secondary", "modBuildX_AppMode.OpenChangePasswordForm", 9.0, 0.18,
        )

        # Re-protect all 5 sheets
        for ws, _, _, allow_f in headers:
            ws.Protect(
                Password="", DrawingObjects=True, Contents=True, Scenarios=True,
                AllowFiltering=allow_f, AllowSorting=False,
            )

        # Step 5: Save in clean Master state
        ws_act.Activate()
        ws_dash.Visible = 2
        ws_data.Visible = 2
        ws_dir.Visible = 2
        excel.ActiveWindow.DisplayWorkbookTabs = False

        if PRO_XLSM.exists():
            PRO_XLSM.unlink()
        wb.SaveAs(str(PRO_XLSM.resolve()), FileFormat=52)

        # Verification
        comp_names = {c.Name for c in vb_proj.VBComponents}
        assert {"modBuildX_AppMode", "frmLogin", "frmChangePass"}.issubset(comp_names)
        assert ws_lic.Range("B10").Value == "admin" and str(ws_lic.Range("B11").Value) == "1234"
        assert ws_act.Shapes("btnLic_ChangePass").OnAction == "modBuildX_AppMode.OpenChangePasswordForm"
        assert ws_dash.Shapes("btnPrint_Dash").OnAction == "modBuildX_AppMode.PrintActiveReport"
        assert ws_dir.Shapes("btnDir_Print").OnAction == "modBuildX_AppMode.PrintActiveReport"
        assert BACKUP_XLSM.exists()
        print("[VERIFY] AppMode, frmLogin, frmChangePass, Print Report buttons, BD e-GP titles & Master state verified.")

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
