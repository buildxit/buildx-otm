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

MENU_SHEETS = ["Dashboard", "Data Sheet", "Saved Tenders", "Activation", "About Us"]
NAV_POSITIONS = [
    ("btnNav_Dashboard", 338.0, 80.0),
    ("btnNav_Data_Sheet", 422.0, 80.0),
    ("btnNav_Saved_Tenders", 506.0, 80.0),
    ("btnNav_Activation", 590.0, 80.0),
    ("btnNav_About_Us", 674.0, 80.0),
]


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

        for sname in MENU_SHEETS:
            ws = wb.Worksheets(sname)
            if ws.ProtectContents:
                ws.Unprotect(SHEET_PW)

            # Tighten existing 5 nav buttons slightly so all 6 fit cleanly before picLogo_Dir (L=886)
            for nav_name, left_pos, width_val in NAV_POSITIONS:
                for shp in ws.Shapes:
                    if shp.Name == nav_name:
                        shp.Left = left_pos
                        shp.Top = 7.0
                        shp.Width = width_val
                        shp.Height = 24.0
                        break

            # Remove any stale/duplicate btnCheckUpdates
            for shp in list(ws.Shapes):
                if shp.Name == "btnCheckUpdates":
                    shp.Delete()

            btn = ws.Shapes.AddShape(MSO_SHAPE_ROUNDED_RECT, 758.0, 7.0, 116.0, 24.0)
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
            tf.TextRange.Font.Size = 8.5
            tf.TextRange.Font.Bold = True
            tf.TextRange.Font.Fill.ForeColor.RGB = rgb(15, 23, 42)
            tf.VerticalAnchor = 3
            tf.TextRange.ParagraphFormat.Alignment = 2
            tf.MarginLeft = 4
            tf.MarginRight = 4
            tf.MarginTop = 2
            tf.MarginBottom = 2
            tf.WordWrap = 0

            btn.OnAction = "modBuildX_Updater.CheckForUpdatesManual"

            allow_filter = sname in ("Data Sheet", "Saved Tenders")
            ws.Protect(SHEET_PW, True, True, True, False, False, False, False, False, False, False, False, False, False, allow_filter, False)

            # Verify zero overlaps with any other shape on this sheet
            overlaps = [s.Name for s in ws.Shapes if s.Name != "btnCheckUpdates" and shapes_overlap(btn, s)]
            if overlaps:
                raise RuntimeError(f"Overlap on {sname}: {overlaps}")
            print(f"{sname}: btnCheckUpdates OK (L={btn.Left:.1f}, T={btn.Top:.1f}, W={btn.Width:.1f}, H={btn.Height:.1f}, PrintObject={btn.DrawingObject.PrintObject}, Overlaps=0)")

        # Recalculate & error scan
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
        wb.Worksheets("About Us").Visible = XL_SHEET_VISIBLE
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
