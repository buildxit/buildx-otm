import os
import shutil
import pythoncom
import win32com.client

PROJECT_DIR = os.path.dirname(os.path.abspath(__file__))
SRC_XLSM = os.path.join(PROJECT_DIR, "BuildX_OTM_Tender_Evaluation_PRO_250.xlsm")
DIST_DIR = os.path.join(PROJECT_DIR, "dist")
DIST_XLSM = os.path.join(DIST_DIR, "BuildX_OTM_Tender_Evaluation_PRO_250.xlsm")
SHEET_PW = "S@3700"

XL_SHEET_VISIBLE = -1
XL_SHEET_VERY_HIDDEN = 2
ERR_TOKENS = ("#REF!", "#DIV/0!", "#VALUE!", "#NAME?", "#N/A", "#NUM!", "#NULL!")


def unprotect_any(ws) -> None:
    if not ws.ProtectContents:
        return
    for pwd in (SHEET_PW, ""):
        try:
            ws.Unprotect(pwd)
            if not ws.ProtectContents:
                return
        except Exception:
            pass
    raise RuntimeError(f"Could not unprotect {ws.Name}")


def protect_std(ws, allow_filter: bool = False) -> None:
    ws.Protect(
        Password=SHEET_PW,
        DrawingObjects=True,
        Contents=True,
        Scenarios=True,
        UserInterfaceOnly=True,
        AllowFiltering=allow_filter,
        AllowSorting=False,
    )


def scan_sheet_errors(ws, max_r: int, max_c: int) -> list:
    found = []
    for r in range(1, max_r + 1):
        for c in range(1, max_c + 1):
            t = str(ws.Cells(r, c).Text)
            if t in ERR_TOKENS or (t.startswith("#") and t != "###"):
                found.append((ws.Name, r, c, t))
    return found


def build_release(src_path: str = SRC_XLSM, out_path: str = DIST_XLSM) -> None:
    os.makedirs(os.path.dirname(out_path), exist_ok=True)
    shutil.copy2(src_path, out_path)

    pythoncom.CoInitialize()
    excel = None
    wb = None
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        excel.DisplayAlerts = False
        excel.EnableEvents = False

        wb = excel.Workbooks.Open(out_path)

        # 1. Strip demo/unsaved inputs on Data Sheet (preserve all formulas)
        ws_data = wb.Worksheets("Data Sheet")
        unprotect_any(ws_data)
        ws_data.Range("C3:E6").ClearContents()
        ws_data.Range("B11:C260").ClearContents()
        ws_data.Range("E11:E260").ClearContents()
        protect_std(ws_data, allow_filter=True)

        # 2. Clear Database & Saved Tenders demo rows
        ws_db = wb.Worksheets("Database")
        unprotect_any(ws_db)
        last_db = ws_db.Cells(ws_db.Rows.Count, 1).End(-4162).Row
        if last_db >= 2:
            ws_db.Rows(f"2:{last_db}").ClearContents()
        protect_std(ws_db, allow_filter=False)

        ws_st = wb.Worksheets("Saved Tenders")
        unprotect_any(ws_st)
        ws_st.Range("A8:H107").ClearContents()
        protect_std(ws_st, allow_filter=True)

        # 3. Reset LicenseData to clean Master state (no baked-in dev Device ID or key)
        ws_lic = wb.Worksheets("LicenseData")
        unprotect_any(ws_lic)
        ws_lic.Range("B1:B5").ClearContents()
        ws_lic.Range("B10").Value = "buildx"
        ws_lic.Range("B11").Value = "1234"
        ws_lic.Range("B12").Value = 0
        ws_lic.Range("B13").Value = 0
        ws_lic.Range("B14:B16").ClearContents()
        protect_std(ws_lic, allow_filter=False)

        # 4. Reset Activation UI to clean NOT ACTIVATED state
        ws_act = wb.Worksheets("Activation")
        unprotect_any(ws_act)
        ws_act.Range("C5").Value = ""
        ws_act.Range("C6").Value = "NOT ACTIVATED"
        ws_act.Range("C7").Value = ""
        ws_act.Range("C8").Value = ""
        ws_act.Range("C10").ClearContents()
        protect_std(ws_act, allow_filter=False)

        # 5. Recalculate & verify 0 formula errors across all sheets
        excel.CalculateFull()
        errors = []
        for sname, mr, mc in [
            ("Data Sheet", 260, 12),
            ("Evaluation Result", 42, 8),
            ("Dashboard", 35, 10),
            ("Saved Tenders", 110, 8),
            ("Activation", 40, 10),
            ("About Us", 40, 12),
            ("LicenseData", 25, 4),
            ("Database", 10, 13),
        ]:
            errors.extend(scan_sheet_errors(wb.Worksheets(sname), mr, mc))
        if errors:
            raise RuntimeError(f"Formula errors detected in release build: {errors[:5]}")

        # 6. Set clean Master visibility & App Mode
        ws_act.Visible = XL_SHEET_VISIBLE
        wb.Worksheets("About Us").Visible = XL_SHEET_VISIBLE
        wb.Worksheets("Dashboard").Visible = XL_SHEET_VERY_HIDDEN
        wb.Worksheets("Evaluation Result").Visible = XL_SHEET_VERY_HIDDEN
        ws_data.Visible = XL_SHEET_VERY_HIDDEN
        ws_st.Visible = XL_SHEET_VERY_HIDDEN
        ws_lic.Visible = XL_SHEET_VERY_HIDDEN
        ws_db.Visible = XL_SHEET_VERY_HIDDEN
        ws_act.Activate()

        win = excel.ActiveWindow
        win.DisplayWorkbookTabs = False
        win.DisplayHeadings = False

        wb.Save()
        print(f"Clean release built: {out_path} ({os.path.getsize(out_path)} bytes), 0 formula errors.")
    finally:
        if wb is not None:
            wb.Close(SaveChanges=False)
        if excel is not None:
            excel.Quit()
        pythoncom.CoUninitialize()


if __name__ == "__main__":
    build_release()
