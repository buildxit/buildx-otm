import os
import tempfile
import winreg
import pythoncom
import win32com.client

PROJECT_DIR = r"d:\BizDrive SOHEL\Business Documents\OTM Tender Evaluation\OTM Evaluation Project"
XLSM_PATH = os.path.join(PROJECT_DIR, "BuildX_OTM_Tender_Evaluation_PRO_250.xlsm")
LOGO_PATH = os.path.join(PROJECT_DIR, "buildx_logo.png")
SHEET_PW = "S@3700"

XL_SHEET_VISIBLE = -1
XL_SHEET_VERY_HIDDEN = 2
XL_TYPE_PDF = 0
XL_QUALITY_MINIMUM = 1
MSO_SHAPE_ROUNDED_RECT = 5
ERR_TOKENS = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!")

NAV_ITEMS = [
    ("btnNav_Dashboard", "Dashboard", "modBuildX_OTM.NavToDashboard", 332.0, 68.0),
    ("btnNav_EvalResult", "Eval Result", "modBuildX_OTM.NavToEvaluationResult", 404.0, 70.0),
    ("btnNav_Data_Sheet", "Data Sheet", "modBuildX_OTM.NavToDataSheet", 478.0, 68.0),
    ("btnNav_Saved_Tenders", "Saved Tenders", "modBuildX_OTM.NavToSavedTenders", 550.0, 78.0),
    ("btnNav_Activation", "License", "modBuildX_OTM.NavToActivation", 632.0, 62.0),
    ("btnNav_About_Us", "About Us", "modBuildX_OTM.NavToAboutUs", 698.0, 64.0),
    ("btnCheckUpdates", "Check for Updates", "modBuildX_Updater.CheckForUpdatesManual", 766.0, 110.0),
]


def load_code(filename: str) -> str:
    with open(os.path.join(PROJECT_DIR, filename), "r", encoding="utf-8") as f:
        lines = f.readlines()
    return "".join(line for line in lines if not line.strip().startswith("Attribute VB_Name"))


def rgb(r: int, g: int, b: int) -> int:
    return r | (g << 8) | (b << 16)


def clear_reg_license() -> None:
    sub = r"Software\VB and VBA Program Settings\BuildX_OTM_Pro\License"
    try:
        winreg.DeleteKey(winreg.HKEY_CURRENT_USER, sub)
    except FileNotFoundError:
        pass


def style_nav_button(shp, text: str, macro: str, active: bool = False) -> None:
    shp.Fill.Visible = True
    shp.Fill.Solid()
    if active:
        shp.Fill.ForeColor.RGB = rgb(15, 23, 42)
        fg = rgb(255, 255, 255)
    else:
        shp.Fill.ForeColor.RGB = rgb(255, 255, 255)
        fg = rgb(15, 23, 42)
    shp.Line.Visible = True
    shp.Line.ForeColor.RGB = rgb(203, 213, 225)
    shp.Line.Weight = 1.0
    shp.Shadow.Type = 21
    shp.Shadow.Visible = True
    shp.Shadow.Transparency = 0.85
    shp.Shadow.Blur = 4
    shp.Shadow.OffsetX = 0
    shp.Shadow.OffsetY = 1.5
    shp.Placement = 3
    shp.DrawingObject.PrintObject = False

    tf = shp.TextFrame2
    tf.TextRange.Text = text
    tf.TextRange.Font.Name = "Segoe UI"
    tf.TextRange.Font.Size = 8.0
    tf.TextRange.Font.Bold = True
    tf.TextRange.Font.Fill.ForeColor.RGB = fg
    tf.VerticalAnchor = 3
    tf.TextRange.ParagraphFormat.Alignment = 2
    tf.MarginLeft = 3
    tf.MarginRight = 3
    tf.MarginTop = 2
    tf.MarginBottom = 2
    tf.WordWrap = 0
    shp.OnAction = macro


def apply_top_nav_bar(ws, active_name: str) -> None:
    nav_names = {x[0] for x in NAV_ITEMS}
    for shp in list(ws.Shapes):
        if shp.Name in nav_names or shp.Name.startswith("btnNav_"):
            shp.Delete()

    for name, label, macro, left_pos, width_val in NAV_ITEMS:
        btn = ws.Shapes.AddShape(MSO_SHAPE_ROUNDED_RECT, left_pos, 7.0, width_val, 24.0)
        btn.Name = name
        style_nav_button(btn, label, macro, active=(name == active_name))


def build_dashboard_hub(wb) -> object:
    for ws in list(wb.Worksheets):
        if ws.Name == "Dashboard":
            ws.Delete()
            break

    ws_eval = wb.Worksheets("Evaluation Result")
    ws_hub = wb.Worksheets.Add(Before=ws_eval)
    ws_hub.Name = "Dashboard"

    # Page background & widths
    ws_hub.Cells.Interior.Color = rgb(248, 250, 252)  # #F8FAFC
    ws_hub.Cells.Font.Name = "Segoe UI"
    ws_hub.Cells.Font.Size = 10
    ws_hub.Cells.Font.Color = rgb(15, 23, 42)

    col_widths = {1: 3.0, 2: 22.0, 3: 22.0, 4: 22.0, 5: 22.0, 6: 22.0, 7: 3.0, 8: 22.0, 9: 22.0, 10: 22.0}
    for c, w in col_widths.items():
        ws_hub.Columns(c).ColumnWidth = w

    ws_hub.Rows(1).RowHeight = 36
    ws_hub.Range("A1:J1").Interior.Color = rgb(255, 255, 255)
    ws_hub.Range("B1").Value = "BuildX OTM PRO — Home & Control Hub"
    ws_hub.Range("B1").Font.Size = 13
    ws_hub.Range("B1").Font.Bold = True
    ws_hub.Range("B1").VerticalAlignment = -4108

    # Hero Brand Card (B3:F7)
    ws_hub.Range("B3:F7").Interior.Color = rgb(255, 255, 255)
    ws_hub.Range("B3:F7").Borders.LineStyle = 1
    ws_hub.Range("B3:F7").Borders.Color = rgb(226, 232, 240)
    ws_hub.Range("B3:F7").Borders(11).LineStyle = -4142
    ws_hub.Range("B3:F7").Borders(12).LineStyle = -4142

    if os.path.exists(LOGO_PATH):
        pic = ws_hub.Shapes.AddPicture(LOGO_PATH, False, True, 28.0, 54.0, 104.0, 52.0)
        pic.Name = "picHubLogo"
        pic.Placement = 3
        pic.DrawingObject.PrintObject = False

    ws_hub.Range("D4").Value = "BuildX Engineering Ltd."
    ws_hub.Range("D4").Font.Size = 14
    ws_hub.Range("D4").Font.Bold = True
    ws_hub.Range("D5").Value = "Choto Chowrasta, Patuakhali Sadar"
    ws_hub.Range("D5").Font.Size = 9.5
    ws_hub.Range("D5").Font.Color = rgb(71, 85, 105)
    ws_hub.Range("D6").Value = "BuildX OTM Tender Evaluation System — Version 3.5.0"
    ws_hub.Range("D6").Font.Size = 9.5
    ws_hub.Range("D6").Font.Bold = True
    ws_hub.Range("D6").Font.Color = rgb(37, 99, 235)

    # Developer Credit Card (H3:J7)
    ws_hub.Range("H3:J7").Interior.Color = rgb(255, 255, 255)
    ws_hub.Range("H3:J7").Borders.LineStyle = 1
    ws_hub.Range("H3:J7").Borders.Color = rgb(226, 232, 240)
    ws_hub.Range("H3:J7").Borders(11).LineStyle = -4142
    ws_hub.Range("H3:J7").Borders(12).LineStyle = -4142

    ws_hub.Range("H4").Value = "DEVELOPER & SUPPORT"
    ws_hub.Range("H4").Font.Size = 8.5
    ws_hub.Range("H4").Font.Bold = True
    ws_hub.Range("H4").Font.Color = rgb(100, 116, 139)
    ws_hub.Range("H5").Value = "Mohammad Sohel Rana"
    ws_hub.Range("H5").Font.Size = 12
    ws_hub.Range("H5").Font.Bold = True
    ws_hub.Range("H6").Value = "WhatsApp: 01711-370852"
    ws_hub.Range("H6").Font.Size = 9.5
    ws_hub.Range("H6").Font.Color = rgb(71, 85, 105)

    # System Overview & Capabilities Card (B9:F16)
    ws_hub.Range("B9:F16").Interior.Color = rgb(255, 255, 255)
    ws_hub.Range("B9:F16").Borders.LineStyle = 1
    ws_hub.Range("B9:F16").Borders.Color = rgb(226, 232, 240)
    ws_hub.Range("B9:F16").Borders(11).LineStyle = -4142
    ws_hub.Range("B9:F16").Borders(12).LineStyle = -4142

    ws_hub.Range("B10").Value = "SYSTEM CAPABILITIES & STANDARDS (v3.5.0)"
    ws_hub.Range("B10").Font.Size = 9.5
    ws_hub.Range("B10").Font.Bold = True
    ws_hub.Range("B10").Font.Color = rgb(15, 23, 42)
    bullets = [
        "•  PPR 2025 (Schedule-18) SLT Evaluation & 1.10× OCE Screening",
        "•  Generic Dual-Format e-GP Opening Report PDF Auto-Import (Cols 2 & 7)",
        "•  Screen-Only #EFF6FF Input Highlights (Auto-Cleared on Print & PDF)",
        "•  <300 KB Vector PDF Reports & Built-in Saved Tenders Database",
        "•  GitHub Auto-Updater (buildxit/buildx-otm) & Device-Locked Licensing",
    ]
    for idx, txt in enumerate(bullets):
        c = ws_hub.Cells(11 + idx, 2)
        c.Value = txt
        c.Font.Size = 9.5
        c.Font.Color = rgb(51, 65, 85)

    # Quick Launch Control Panel (H9:J16)
    ws_hub.Range("H9:J16").Interior.Color = rgb(255, 255, 255)
    ws_hub.Range("H9:J16").Borders.LineStyle = 1
    ws_hub.Range("H9:J16").Borders.Color = rgb(226, 232, 240)
    ws_hub.Range("H9:J16").Borders(11).LineStyle = -4142
    ws_hub.Range("H9:J16").Borders(12).LineStyle = -4142
    ws_hub.Range("H10").Value = "QUICK WORKSPACE LAUNCH"
    ws_hub.Range("H10").Font.Size = 9.5
    ws_hub.Range("H10").Font.Bold = True

    hub_cards = [
        ("btnHub_EvalResult", "Open Evaluation Result", "modBuildX_OTM.NavToEvaluationResult", 500.0, 178.0),
        ("btnHub_DataSheet", "Open Data Sheet", "modBuildX_OTM.NavToDataSheet", 500.0, 214.0),
        ("btnHub_Saved", "Saved Tenders", "modBuildX_OTM.NavToSavedTenders", 500.0, 250.0),
        ("btnHub_License", "License & Activation", "modBuildX_OTM.NavToActivation", 694.0, 178.0),
        ("btnHub_About", "About Us", "modBuildX_OTM.NavToAboutUs", 694.0, 214.0),
        ("btnHub_Updates", "Check for Updates", "modBuildX_Updater.CheckForUpdatesManual", 694.0, 250.0),
    ]
    for name, cap, macro, l_pos, t_pos in hub_cards:
        b = ws_hub.Shapes.AddShape(MSO_SHAPE_ROUNDED_RECT, l_pos, t_pos, 182.0, 28.0)
        b.Name = name
        style_nav_button(b, cap, macro, active=(name == "btnHub_EvalResult"))
        b.TextFrame2.TextRange.Font.Size = 9.0

    apply_top_nav_bar(ws_hub, "btnNav_Dashboard")
    return ws_hub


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

        # 1. Inject updated VBA modules
        for comp_name, fname in [
            ("modBuildX_License", "modBuildX_License.bas"),
            ("modBuildX_OTM", "modBuildX_OTM.bas"),
            ("modBuildX_PdfExport", "modBuildX_PdfExport.bas"),
            ("ThisWorkbook", "ThisWorkbook_Events.cls"),
        ]:
            cm = vb_proj.VBComponents(comp_name).CodeModule
            if cm.CountOfLines > 0:
                cm.DeleteLines(1, cm.CountOfLines)
            cm.AddFromString(load_code(fname))
            print(f"Updated {comp_name} ({cm.CountOfLines} lines)")

        # 2. Rename Dashboard -> Evaluation Result
        ws_eval = wb.Worksheets("Dashboard")
        ws_eval.Visible = XL_SHEET_VISIBLE
        if ws_eval.ProtectContents:
            ws_eval.Unprotect(SHEET_PW)
        ws_eval.Name = "Evaluation Result"
        for shp in ws_eval.Shapes:
            if shp.Name == "btnPdf_Dash":
                shp.OnAction = "modBuildX_PdfExport.ExportEvaluationResultPDF"
        print("Renamed Dashboard -> Evaluation Result.")

        # 3. Build new Dashboard Home & Control Hub
        ws_hub = build_dashboard_hub(wb)
        print("Created new Dashboard (Home & Control Hub).")

        # 4. Update top nav bar on all 6 UI sheets
        nav_targets = [
            ("Dashboard", "btnNav_Dashboard", False),
            ("Evaluation Result", "btnNav_EvalResult", False),
            ("Data Sheet", "btnNav_Data_Sheet", True),
            ("Saved Tenders", "btnNav_Saved_Tenders", True),
            ("Activation", "btnNav_Activation", False),
            ("About Us", "btnNav_About_Us", False),
        ]
        for sname, active_btn, allow_f in nav_targets:
            ws = wb.Worksheets(sname)
            if ws.ProtectContents:
                ws.Unprotect(SHEET_PW)
            apply_top_nav_bar(ws, active_btn)
            ws.Protect(SHEET_PW, True, True, True, False, False, False, False, False, False, False, False, False, False, allow_f, False)

        # 5. Add Show Evaluation Result button on Data Sheet
        ws_data = wb.Worksheets("Data Sheet")
        ws_data.Visible = XL_SHEET_VISIBLE
        if ws_data.ProtectContents:
            ws_data.Unprotect(SHEET_PW)
        for shp in list(ws_data.Shapes):
            if shp.Name == "btnShowEvalResult":
                shp.Delete()
        btn_eval = ws_data.Shapes.AddShape(MSO_SHAPE_ROUNDED_RECT, 939.1, 191.0, 126.0, 28.0)
        btn_eval.Name = "btnShowEvalResult"
        style_nav_button(btn_eval, "Show Evaluation Result", "modBuildX_OTM.ShowEvaluationResult", active=False)
        btn_eval.TextFrame2.TextRange.Font.Size = 8.5
        ws_data.Protect(SHEET_PW, True, True, True, False, False, False, False, False, False, False, False, False, False, True, False)
        print("Added btnShowEvalResult on Data Sheet.")

        # 6. Test licensed startup routing -> Dashboard, ShowEvaluationResult -> Evaluation Result, PDFs (<300 KB)
        ws_lic = wb.Worksheets("LicenseData")
        dev_id = excel.Run("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm!GetDeviceID")
        valid_key = excel.Run("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm!ComputeActivationKey", dev_id, "20271231", 1)
        if ws_lic.ProtectContents:
            ws_lic.Unprotect(SHEET_PW)
        ws_lic.Range("B1").Value = dev_id
        ws_lic.Range("B2").Value = valid_key
        ws_lic.Range("B3").Value = "20271231"
        ws_lic.Range("B4").Value = "20261221"
        ws_lic.Range("B12").Value = 1
        ws_lic.Protect(SHEET_PW, True, True, True, False, False, False, False, False, False, False, False, False, False, True, False)

        excel.Run("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm!CheckLicenseOnOpen")
        assert wb.ActiveSheet.Name == "Dashboard"
        excel.Run("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm!ShowEvaluationResult")
        assert wb.ActiveSheet.Name == "Evaluation Result"
        print("Routing test PASSED: licensed open -> Dashboard, ShowEvaluationResult -> Evaluation Result.")

        with tempfile.TemporaryDirectory() as tmpdir:
            eval_pdf = os.path.join(tmpdir, "EvalResult.pdf")
            data_pdf = os.path.join(tmpdir, "DataSheet.pdf")
            ws_eval.ExportAsFixedFormat(XL_TYPE_PDF, eval_pdf, XL_QUALITY_MINIMUM, False, False, OpenAfterPublish=False)
            excel.Run("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm!ApplyDataSheetInputHighlight", False)
            ws_data.ExportAsFixedFormat(XL_TYPE_PDF, data_pdf, XL_QUALITY_MINIMUM, False, False, OpenAfterPublish=False)
            excel.Run("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm!ApplyDataSheetInputHighlight", True)
            ekb = os.path.getsize(eval_pdf) / 1024.0
            dkb = os.path.getsize(data_pdf) / 1024.0
            print(f"PDF export test PASSED: Evaluation Result={ekb:.1f} KB, Data Sheet={dkb:.1f} KB")
            assert ekb < 300.0 and dkb < 300.0

        # 7. Reset LicenseData & test unlicensed fail-closed
        clear_reg_license()
        excel.Run("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm!ClearLocalLicenseRegistry")
        if ws_lic.ProtectContents:
            ws_lic.Unprotect(SHEET_PW)
        ws_lic.Range("B1:B5").ClearContents()
        ws_lic.Range("B10").Value = "buildx"
        ws_lic.Range("B11").Value = "1234"
        ws_lic.Range("B12").Value = 0
        ws_lic.Range("B13").Value = 0
        ws_lic.Range("B14:B16").ClearContents()
        ws_lic.Protect(SHEET_PW, True, True, True, False, False, False, False, False, False, False, False, False, False, True, False)

        print("Debug B1:B5 after clear:", ws_lic.Range("B1:B5").Value)
        res_unlic = excel.Run("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm!IsSubscriptionActive", False)
        print("Unlicensed IsSubscriptionActive:", repr(res_unlic), "Dashboard.Visible:", ws_hub.Visible, "EvalResult.Visible:", ws_eval.Visible)
        assert not res_unlic
        assert ws_hub.Visible == XL_SHEET_VERY_HIDDEN
        assert ws_eval.Visible == XL_SHEET_VERY_HIDDEN

        # 8. Formula error scan & clean Master state
        excel.CalculateFull()
        errs = []
        for sname, mr, mc in [
            ("Data Sheet", 260, 12), ("Evaluation Result", 42, 8), ("Dashboard", 35, 10),
            ("Saved Tenders", 110, 8), ("Activation", 40, 10), ("About Us", 40, 12),
            ("LicenseData", 25, 4), ("Database", 10, 13),
        ]:
            errs.extend(scan_sheet_errors(wb.Worksheets(sname), mr, mc))
        if errs:
            raise RuntimeError(f"Formula errors detected: {errs[:5]}")
        print("Formula error scan: 0 errors across all 8 sheets.")

        wb.Worksheets("Activation").Visible = XL_SHEET_VISIBLE
        wb.Worksheets("About Us").Visible = XL_SHEET_VISIBLE
        ws_hub.Visible = XL_SHEET_VERY_HIDDEN
        ws_eval.Visible = XL_SHEET_VERY_HIDDEN
        ws_data.Visible = XL_SHEET_VERY_HIDDEN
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
