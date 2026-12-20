import os
import json
import pythoncom
import win32com.client

PROJECT_DIR = r"d:\BizDrive SOHEL\Business Documents\OTM Tender Evaluation\OTM Evaluation Project"
XLSM_PATH = os.path.join(PROJECT_DIR, "BuildX_OTM_Tender_Evaluation_PRO_250.xlsm")
UPDATER_BAS = os.path.join(PROJECT_DIR, "modBuildX_Updater.bas")
THISWB_CLS = os.path.join(PROJECT_DIR, "ThisWorkbook_Events.cls")
VERSION_JSON = os.path.join(PROJECT_DIR, "version.json")
SHEET_PW = "S@3700"

XL_SHEET_VISIBLE = -1
XL_SHEET_VERY_HIDDEN = 2
VBEXT_CT_STD_MODULE = 1
VBEXT_CT_MSFORM = 3
MSO_SHAPE_ROUNDED_RECT = 5
ERR_TOKENS = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!")

FRM_UPDATE_CODE = '''Option Explicit
Public UserAction As String

Public Sub SetUpdateInfo(ByVal curVer As String, ByVal newVer As String, _
                         ByVal relDate As String, ByVal chgLog As String)
    Me.lblHeading.Caption = "Update Available: v" & newVer & " (Current: v" & curVer & ")"
    If relDate <> "" Then
        Me.lblMeta.Caption = "Release Date: " & relDate & "  |  GitHub: buildxit/buildx-otm"
    Else
        Me.lblMeta.Caption = "GitHub Repository: buildxit/buildx-otm"
    End If
    Me.txtChangelog.Text = IIf(chgLog <> "", chgLog, "Performance improvements and bug fixes.")
End Sub

Private Sub UserForm_Initialize()
    UserAction = "LATER"
End Sub

Private Sub btnUpdateNow_Click()
    UserAction = "UPDATE"
    Me.Hide
End Sub

Private Sub btnRemindLater_Click()
    UserAction = "LATER"
    Me.Hide
End Sub
'''


def load_code(path: str) -> str:
    with open(path, "r", encoding="utf-8") as f:
        lines = f.readlines()
    return "".join(line for line in lines if not line.strip().startswith("Attribute VB_Name"))


def rgb(r: int, g: int, b: int) -> int:
    return r | (g << 8) | (b << 16)


def ensure_std_module(vb_proj, name: str, code: str) -> None:
    comp = None
    for c in vb_proj.VBComponents:
        if c.Name == name:
            comp = c
            break
    if comp is None:
        comp = vb_proj.VBComponents.Add(VBEXT_CT_STD_MODULE)
        comp.Name = name
    cm = comp.CodeModule
    if cm.CountOfLines > 0:
        cm.DeleteLines(1, cm.CountOfLines)
    cm.AddFromString(code)


def ensure_update_form(vb_proj) -> None:
    for c in vb_proj.VBComponents:
        if c.Name == "frmUpdateNotice":
            cm = c.CodeModule
            if cm.CountOfLines > 0:
                cm.DeleteLines(1, cm.CountOfLines)
            cm.AddFromString(FRM_UPDATE_CODE)
            return

    uf = vb_proj.VBComponents.Add(VBEXT_CT_MSFORM)
    uf.Name = "frmUpdateNotice"
    uf.Properties("Caption").Value = "BuildX OTM PRO — Software Update"
    uf.Properties("Width").Value = 400
    uf.Properties("Height").Value = 270
    uf.Properties("BackColor").Value = 0xF8FAFC

    d = uf.Designer
    lbl_h = d.Controls.Add("Forms.Label.1", "lblHeading", True)
    lbl_h.Left, lbl_h.Top, lbl_h.Width, lbl_h.Height = 16, 12, 360, 20
    lbl_h.Font.Name, lbl_h.Font.Size, lbl_h.Font.Bold = "Segoe UI", 11, True
    lbl_h.ForeColor = rgb(15, 23, 42)
    lbl_h.BackStyle = 0

    lbl_m = d.Controls.Add("Forms.Label.1", "lblMeta", True)
    lbl_m.Left, lbl_m.Top, lbl_m.Width, lbl_m.Height = 16, 34, 360, 16
    lbl_m.Font.Name, lbl_m.Font.Size = "Segoe UI", 8.5
    lbl_m.ForeColor = rgb(71, 85, 105)
    lbl_m.BackStyle = 0

    tb = d.Controls.Add("Forms.TextBox.1", "txtChangelog", True)
    tb.Left, tb.Top, tb.Width, tb.Height = 16, 56, 360, 132
    tb.MultiLine = True
    tb.Locked = True
    tb.ScrollBars = 2
    tb.Font.Name, tb.Font.Size = "Segoe UI", 9

    b1 = d.Controls.Add("Forms.CommandButton.1", "btnUpdateNow", True)
    b1.Caption = "Update Now"
    b1.Left, b1.Top, b1.Width, b1.Height = 16, 202, 174, 28
    b1.Default = True
    b1.BackColor = rgb(15, 23, 42)
    b1.ForeColor = rgb(255, 255, 255)
    b1.Font.Name, b1.Font.Size, b1.Font.Bold = "Segoe UI", 9.5, True

    b2 = d.Controls.Add("Forms.CommandButton.1", "btnRemindLater", True)
    b2.Caption = "Remind Later"
    b2.Left, b2.Top, b2.Width, b2.Height = 202, 202, 174, 28
    b2.Cancel = True
    b2.Font.Name, b2.Font.Size = "Segoe UI", 9.5

    cm = uf.CodeModule
    cm.AddFromString(FRM_UPDATE_CODE)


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
        vb_proj = wb.VBProject

        # 1. Inject modBuildX_Updater, ThisWorkbook, frmUpdateNotice
        ensure_std_module(vb_proj, "modBuildX_Updater", load_code(UPDATER_BAS))
        cm_wb = vb_proj.VBComponents("ThisWorkbook").CodeModule
        if cm_wb.CountOfLines > 0:
            cm_wb.DeleteLines(1, cm_wb.CountOfLines)
        cm_wb.AddFromString(load_code(THISWB_CLS))
        ensure_update_form(vb_proj)
        print("Injected modBuildX_Updater, ThisWorkbook, and frmUpdateNotice.")

        # 2. Add Check for Updates button on About Us
        ws_about = wb.Worksheets("About Us")
        if ws_about.ProtectContents:
            ws_about.Unprotect(SHEET_PW)
        for shp in list(ws_about.Shapes):
            if shp.Name == "btnCheckUpdates":
                shp.Delete()

        btn = ws_about.Shapes.AddShape(MSO_SHAPE_ROUNDED_RECT, 29.5, 334.8, 148.0, 28.0)
        btn.Name = "btnCheckUpdates"
        btn.Fill.Visible = True
        btn.Fill.Solid()
        btn.Fill.ForeColor.RGB = rgb(255, 255, 255)
        btn.Line.Visible = True
        btn.Line.ForeColor.RGB = rgb(203, 213, 225)
        btn.Line.Weight = 1.0
        btn.Shadow.Type = 21
        btn.Shadow.Visible = True
        btn.Shadow.Transparency = 0.85
        btn.Shadow.Blur = 4
        btn.Shadow.OffsetX = 0
        btn.Shadow.OffsetY = 1.5
        btn.Placement = 3
        btn.DrawingObject.PrintObject = False

        tf = btn.TextFrame2
        tf.TextRange.Text = "Check for Updates"
        tf.TextRange.Font.Name = "Segoe UI"
        tf.TextRange.Font.Size = 9
        tf.TextRange.Font.Bold = True
        tf.TextRange.Font.Fill.ForeColor.RGB = rgb(15, 23, 42)
        tf.VerticalAnchor = 3
        tf.TextRange.ParagraphFormat.Alignment = 2
        btn.OnAction = "modBuildX_Updater.CheckForUpdatesManual"
        ws_about.Protect(SHEET_PW, True, True, True, False, False, False, False, False, False, False, False, False, False, True, False)
        print(f"Added {btn.Name} on About Us (PrintObject={btn.DrawingObject.PrintObject}).")

        # 3. Verify semantic version & JSON parser helpers via excel.Run
        v_newer = excel.Run("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm!IsNewerVersion", "3.5.0", "3.4.0")
        v_same = excel.Run("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm!IsNewerVersion", "3.4.0", "3.4.0")
        with open(VERSION_JSON, "r", encoding="utf-8") as f:
            v_txt = f.read()
        parsed_ver = excel.Run("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm!ExtractJsonField", v_txt, "version")
        parsed_url = excel.Run("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm!ExtractJsonField", v_txt, "download_url")
        assert v_newer is True and v_same is False
        assert parsed_ver == "3.4.0"
        assert "github.com/buildxit/buildx-otm" in parsed_url
        print(f"Updater helper tests PASSED: IsNewer(3.5.0>3.4.0)={v_newer}, IsNewer(3.4.0>3.4.0)={v_same}, parsed_ver={parsed_ver}")

        # 4. Clean Master state & error scan
        ws_lic = wb.Worksheets("LicenseData")
        if ws_lic.ProtectContents:
            ws_lic.Unprotect(SHEET_PW)
        ws_lic.Range("B10").Value = "buildx"
        ws_lic.Range("B11").Value = "1234"
        ws_lic.Range("B12").Value = 0
        ws_lic.Range("B13").Value = 0
        ws_lic.Range("B14:B16").ClearContents
        ws_lic.Protect(SHEET_PW, True, True, True, False, False, False, False, False, False, False, False, False, False, True, False)

        excel.CalculateFull()
        errs = []
        for sname, mr, mc in [
            ("Data Sheet", 260, 12), ("Dashboard", 42, 8), ("Saved Tenders", 110, 8),
            ("Activation", 40, 10), ("About Us", 40, 12), ("LicenseData", 25, 4), ("Database", 10, 13),
        ]:
            errs.extend(scan_sheet_errors(wb.Worksheets(sname), mr, mc))
        if errs:
            raise RuntimeError(f"Formula errors detected: {errs[:5]}")
        print("Formula error scan: 0 errors across all 7 sheets.")

        wb.Worksheets("Activation").Visible = XL_SHEET_VISIBLE
        ws_about.Visible = XL_SHEET_VISIBLE
        wb.Worksheets("Dashboard").Visible = XL_SHEET_VERY_HIDDEN
        wb.Worksheets("Data Sheet").Visible = XL_SHEET_VERY_HIDDEN
        wb.Worksheets("Saved Tenders").Visible = XL_SHEET_VERY_HIDDEN
        ws_lic.Visible = XL_SHEET_VERY_HIDDEN
        wb.Worksheets("Database").Visible = XL_SHEET_VERY_HIDDEN
        wb.Worksheets("Activation").Activate()

        win = excel.ActiveWindow
        win.DisplayWorkbookTabs = False
        win.DisplayHeadings = False

        wb.Save()
        print("Saved BuildX_OTM_Tender_Evaluation_PRO_250.xlsm in clean Master state.")
    finally:
        if wb is not None:
            wb.Close(SaveChanges=False)
        if excel is not None:
            excel.Quit()
        pythoncom.CoUninitialize()


if __name__ == "__main__":
    main()
