import os
import pythoncom
import win32com.client

PROJECT_DIR = r"d:\BizDrive SOHEL\Business Documents\OTM Tender Evaluation\OTM Evaluation Project"
XLSM_PATH = os.path.join(PROJECT_DIR, "BuildX_OTM_Tender_Evaluation_PRO_250.xlsm")
BAS_PATH = os.path.join(PROJECT_DIR, "modBuildX_OTM.bas")
SHEET_PW = "S@3700"

XL_SHEET_VISIBLE = -1
XL_SHEET_VERY_HIDDEN = 2
MSO_SHAPE_ROUNDED_RECT = 5
ERR_TOKENS = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!")


def load_bas_code(path: str) -> str:
    with open(path, "r", encoding="utf-8") as f:
        lines = f.readlines()
    return "".join(line for line in lines if not line.strip().startswith("Attribute VB_Name"))


def rgb(r: int, g: int, b: int) -> int:
    return r | (g << 8) | (b << 16)


def scan_sheet_errors(ws, max_r: int, max_c: int) -> list:
    found = []
    for r in range(1, max_r + 1):
        for c in range(1, max_c + 1):
            t = str(ws.Cells(r, c).Text)
            if t in ERR_TOKENS or (t.startswith("#") and t != "###"):
                found.append((ws.Name, r, c, t))
    return found


def main() -> None:
    bas_code = load_bas_code(BAS_PATH)

    pythoncom.CoInitialize()
    excel = None
    wb = None
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.EnableEvents = False

        wb = excel.Workbooks.Open(XLSM_PATH)

        # 1. Update modBuildX_OTM
        cm = wb.VBProject.VBComponents("modBuildX_OTM").CodeModule
        if cm.CountOfLines > 0:
            cm.DeleteLines(1, cm.CountOfLines)
        cm.AddFromString(bas_code)
        print(f"Updated modBuildX_OTM ({cm.CountOfLines} lines)")

        ws_data = wb.Worksheets("Data Sheet")
        ws_dash = wb.Worksheets("Dashboard")
        ws_saved = wb.Worksheets("Saved Tenders")
        ws_lic = wb.Worksheets("LicenseData")

        ws_data.Visible = XL_SHEET_VISIBLE
        ws_dash.Visible = XL_SHEET_VISIBLE

        if ws_data.ProtectContents:
            ws_data.Unprotect(SHEET_PW)

        # 2. Remove existing btnQuick_Reset if present, then add cleanly aligned below btnPdf_Data
        for shp in list(ws_data.Shapes):
            if shp.Name == "btnQuick_Reset":
                shp.Delete()

        btn = ws_data.Shapes.AddShape(MSO_SHAPE_ROUNDED_RECT, 939.1, 155.0, 126.0, 28.0)
        btn.Name = "btnQuick_Reset"
        btn.Fill.Visible = True
        btn.Fill.Solid()
        btn.Fill.ForeColor.RGB = rgb(255, 255, 255)  # #FFFFFF
        btn.Line.Visible = True
        btn.Line.ForeColor.RGB = rgb(203, 213, 225)  # #CBD5E1
        btn.Line.Weight = 1.0
        btn.Shadow.Type = 21  # Subtle Soft 3D drop shadow
        btn.Shadow.Visible = True
        btn.Shadow.Transparency = 0.85
        btn.Shadow.Blur = 4
        btn.Shadow.OffsetX = 0
        btn.Shadow.OffsetY = 1.5
        btn.Placement = 3  # xlFreeFloating
        btn.DrawingObject.PrintObject = False

        tf = btn.TextFrame2
        tf.TextRange.Text = "Reset"
        tf.TextRange.Font.Name = "Segoe UI"
        tf.TextRange.Font.Size = 9
        tf.TextRange.Font.Bold = True
        tf.TextRange.Font.Fill.ForeColor.RGB = rgb(15, 23, 42)  # #0F172A
        tf.VerticalAnchor = 3  # msoAnchorMiddle
        tf.TextRange.ParagraphFormat.Alignment = 2  # msoAlignCenter
        tf.MarginLeft = 4
        tf.MarginRight = 4
        tf.MarginTop = 2
        tf.MarginBottom = 2

        btn.OnAction = "modBuildX_OTM.ResetDataSheetInputs"
        ws_data.Protect(SHEET_PW, True, True, True, False, False, False, False, False, False, False, False, False, False, True, False)
        print(f"Added {btn.Name} at Left={btn.Left:.1f}, Top={btn.Top:.1f}, PrintObject={btn.DrawingObject.PrintObject}")

        # 3. Snapshot Data Sheet inputs and Saved Tenders count, test ResetDataSheetInputsCore(True)
        snap_c3_c6 = ws_data.Range("C3:C6").Value
        snap_b_c = ws_data.Range("B11:C260").Value
        snap_e = ws_data.Range("E11:E260").Value
        saved_count_before = ws_saved.Cells(ws_saved.Rows.Count, 1).End(-4162).Row  # xlUp

        excel.Run("BuildX_OTM_Tender_Evaluation_PRO_250.xlsm!ResetDataSheetInputsCore", True)
        excel.CalculateFull()

        assert ws_data.Range("C3").Value is None
        assert ws_data.Range("C5").Value is None
        assert ws_data.Range("B11").Value is None
        assert ws_data.Range("C11").Value is None
        assert ws_data.Range("D11").HasFormula
        assert ws_data.Range("J5").HasFormula
        print("J5 formula:", ws_data.Range("J5").Formula)
        saved_count_after = ws_saved.Cells(ws_saved.Rows.Count, 1).End(-4162).Row
        assert saved_count_before == saved_count_after

        errs_after_reset = scan_sheet_errors(ws_data, 260, 12) + scan_sheet_errors(ws_dash, 42, 8)
        if errs_after_reset:
            raise RuntimeError(f"Errors after reset: {errs_after_reset[:5]}")
        print(f"Reset test PASSED: inputs cleared, formulas intact, 0 errors, Saved Tenders rows={saved_count_after}")

        # 4. Restore pre-test Data Sheet inputs
        if ws_data.ProtectContents:
            ws_data.Unprotect(SHEET_PW)
        ws_data.Range("C3:C6").Value = snap_c3_c6
        ws_data.Range("B11:C260").Value = snap_b_c
        ws_data.Range("E11:E260").Value = snap_e
        ws_data.Protect(SHEET_PW, True, True, True, False, False, False, False, False, False, False, False, False, False, True, False)

        excel.CalculateFull()
        errs_final = scan_sheet_errors(ws_data, 260, 12) + scan_sheet_errors(ws_dash, 42, 8)
        if errs_final:
            raise RuntimeError(f"Errors after restore: {errs_final[:5]}")

        # 5. Master state
        wb.Worksheets("Activation").Visible = XL_SHEET_VISIBLE
        wb.Worksheets("About Us").Visible = XL_SHEET_VISIBLE
        ws_data.Visible = XL_SHEET_VERY_HIDDEN
        ws_dash.Visible = XL_SHEET_VERY_HIDDEN
        ws_saved.Visible = XL_SHEET_VERY_HIDDEN
        ws_lic.Visible = XL_SHEET_VERY_HIDDEN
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
            f"Activation={wb.Worksheets('Activation').Visible}",
            f"AboutUs={wb.Worksheets('About Us').Visible}",
            f"Dashboard={ws_dash.Visible}",
            f"DataSheet={ws_data.Visible}",
            f"SavedTenders={ws_saved.Visible}",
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
