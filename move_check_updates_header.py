import os
import pythoncom
import win32com.client

PROJECT_DIR = r"d:\BizDrive SOHEL\Business Documents\OTM Tender Evaluation\OTM Evaluation Project"
XLSM_PATH = os.path.join(PROJECT_DIR, "BuildX_OTM_Tender_Evaluation_PRO_250.xlsm")
SHEET_PW = "S@3700"

XL_SHEET_VISIBLE = -1
XL_SHEET_VERY_HIDDEN = 2
MSO_SHAPE_ROUNDED_RECT = 5
ERR_TOKENS = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!")


def rgb(r: int, g: int, b: int) -> int:
    return r | (g << 8) | (b << 16)


def shapes_overlap(a, b) -> bool:
    return not (
        a.Left + a.Width <= b.Left + 0.5
        or b.Left + b.Width <= a.Left + 0.5
        or a.Top + a.Height <= b.Top + 0.5
        or b.Top + b.Height <= a.Top + 0.5
    )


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
        ws_about = wb.Worksheets("About Us")

        if ws_about.ProtectContents:
            ws_about.Unprotect(SHEET_PW)

        for shp in list(ws_about.Shapes):
            if shp.Name == "btnCheckUpdates":
                shp.Delete()

        btn = ws_about.Shapes.AddShape(MSO_SHAPE_ROUNDED_RECT, 795.0, 7.0, 122.0, 24.0)
        btn.Name = "btnCheckUpdates"
        btn.Fill.Visible = True
        btn.Fill.Solid()
        btn.Fill.ForeColor.RGB = rgb(255, 255, 255)  # #FFFFFF
        btn.Line.Visible = True
        btn.Line.ForeColor.RGB = rgb(203, 213, 225)  # #CBD5E1
        btn.Line.Weight = 1.0
        btn.Shadow.Type = 21
        btn.Shadow.Visible = True
        btn.Shadow.Transparency = 0.85
        btn.Shadow.Blur = 4
        btn.Shadow.OffsetX = 0
        btn.Shadow.OffsetY = 1.5
        btn.Placement = 3  # xlFreeFloating
        btn.DrawingObject.PrintObject = False

        tf = btn.TextFrame2
        tf.TextRange.Text = "Check for Updates"
        tf.TextRange.Font.Name = "Segoe UI"
        tf.TextRange.Font.Size = 8.5
        tf.TextRange.Font.Bold = True
        tf.TextRange.Font.Fill.ForeColor.RGB = rgb(15, 23, 42)  # #0F172A
        tf.VerticalAnchor = 3  # msoAnchorMiddle
        tf.TextRange.ParagraphFormat.Alignment = 2  # msoAlignCenter
        tf.MarginLeft = 4
        tf.MarginRight = 4
        tf.MarginTop = 2
        tf.MarginBottom = 2
        tf.WordWrap = 0  # msoFalse

        btn.OnAction = "modBuildX_Updater.CheckForUpdatesManual"
        ws_about.Protect(SHEET_PW, True, True, True, False, False, False, False, False, False, False, False, False, False, True, False)

        # Verify zero shape overlaps on About Us
        shps = list(ws_about.Shapes)
        overlaps = []
        for s in shps:
            if s.Name != "btnCheckUpdates" and shapes_overlap(btn, s):
                overlaps.append(s.Name)
        if overlaps:
            raise RuntimeError(f"btnCheckUpdates overlaps with: {overlaps}")
        print(
            f"Moved btnCheckUpdates cleanly: Left={btn.Left:.1f}, Top={btn.Top:.1f}, "
            f"W={btn.Width:.1f}, H={btn.Height:.1f}, PrintObject={btn.DrawingObject.PrintObject}, Overlaps=0"
        )

        # Recalculate & verify 0 formula errors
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

        # Clean Master state
        wb.Worksheets("Activation").Visible = XL_SHEET_VISIBLE
        ws_about.Visible = XL_SHEET_VISIBLE
        wb.Worksheets("Dashboard").Visible = XL_SHEET_VERY_HIDDEN
        wb.Worksheets("Data Sheet").Visible = XL_SHEET_VERY_HIDDEN
        wb.Worksheets("Saved Tenders").Visible = XL_SHEET_VERY_HIDDEN
        wb.Worksheets("LicenseData").Visible = XL_SHEET_VERY_HIDDEN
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
